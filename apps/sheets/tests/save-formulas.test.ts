import { test, expect } from 'vitest'
import { complete, refresh, input, recalculated } from '../src/main/save-formulas'
import { workbookSaveRequestSchema } from '../src/shared/desktop-api'
const idle = async () => {}
const session = { snapshotPath: '/s/workbook.xlsx', sheetNames: new Map([['sheet', 'Data']]) }
function request() {
  return workbookSaveRequestSchema.parse({
    sessionId: '5d4f6f7a-1c2b-4e3d-9a8f-0b1c2d3e4f5a', mode: 'save',
    edits: [{ sheetId: 'sheet', row: 0, column: 0, writeValue: true, value: 8 }],
    structuralOps: [], chartEdits: [], visualEdits: [], visualAdditions: [], tableAdditions: [], pivotAdditions: [],
    sheetOps: [], sheetOrder: [], filterStates: [], hyperlinkEdits: [], cfStates: [], dvStates: [], pageSetupStates: [],
    noteStates: [], formulaValues: [], pivotCacheRefreshPaths: [],
    pivotRefreshUpdates: [], sheetProtections: [], sparklineAdditions: [], definedNamesState: null, removedConnections: [], projectQueries: [],
  })
}
const cell = { sheet: 'Data', row: 0, column: 1, formatted: '10', number: 10, isError: false, isFormula: true, value: { kind: 'number' as const, value: 10 }, reason: null }
const inventory = { cells: [{ row: 0, column: 1, formula: '=A1+2', value: 3 }], sharedGroups: [], indexingComplete: true, truncated: false, unsupported: false }
test('server results fill what the editor did not send; input text is never numeric coercion', async () => {
  expect(input('001')).toBe("'001")
  expect(input('=1')).toBe("'=1")
  expect(input(null, '=A1+2')).toBe('=A1+2')
  const result = await refresh({ formulas: async () => inventory, recalc: async args => {
    expect(args.edits).toEqual([{ sheet: 'Data', row: 0, column: 0, input: '8' }])
    expect(args.reads).toHaveLength(1)
    return { cells: [cell], cached: false }
  } }, session, request(), idle)
  expect(result.values[0]?.cells[0]?.value).toBe(10)
  expect(result.status.kind).toBe('refreshed')
})
test('formula replacement is inventoried and formula-to-constant is removed', async () => {
  const cfg = request()
  cfg.edits.push({ sheetId: 'sheet', row: 0, column: 1, writeValue: true, value: 4 })
  cfg.edits.push({ sheetId: 'sheet', row: 99, column: 2, writeValue: true, value: null, formula: '=A1+2' })
  await refresh({ formulas: async () => inventory, recalc: async args => {
    expect(args.reads).toEqual([{ sheet: 'Data', range: { startRow: 99, endRow: 99, startColumn: 2, endColumn: 2 } }])
    return { cells: [{ ...cell, row: 99, column: 2 }], cached: false }
  } }, session, cfg, idle)
})
for (const cells of [[], [cell, cell], [{ ...cell, column: 2 }]]) test('missing, duplicate or extra native coordinates abort', async () => {
  await expect(refresh({ formulas: async () => inventory, recalc: async () => ({ cells, cached: false }) }, session, request(), idle)).rejects.toThrow('coordinates')
})
for (const flag of ['truncated', 'unsupported'] as const) test(`${flag} inventory is explicitly partial without native work`, async () => {
  const result = await refresh({ formulas: async () => ({ ...inventory, [flag]: true }), recalc: async () => { throw new Error('must not run') } }, session, request(), idle)
  expect(result.status.kind).toBe('not_refreshed')
  expect(result.values).toEqual([])
})
test('a failed recalculation leaves the save going and is tried again on the next one', async () => {
  let calls = 0
  const access = { formulas: async () => inventory, recalc: async () => { calls++; throw new Error('timeout') } }
  for (let save = 0; save < 2; save++) {
    const result = await refresh(access, session, request(), idle)
    expect(result.values).toEqual([])
    expect(result.status.kind).toBe('not_refreshed')
  }
  expect(calls).toBe(2)
})
test('tagged values reject nonfinite numbers, extra keys and invented error codes', () => {
  for (const value of [{ kind: 'number', value: NaN }, { kind: 'error', value: '#ERROR!' }, { kind: 'string', value: '', extra: true }]) {
    expect(() => recalculated.parse({ cells: [{ ...cell, value }], cached: false })).toThrow()
  }
})
test('unsupported results preserve caches and report qualification', async () => {
  const result = await refresh({ formulas: async () => inventory, recalc: async () => ({ cells: [{ ...cell, value: null, reason: 'engine_gap' }], cached: false }) }, session, request(), idle)
  expect(result.values).toEqual([])
  expect(result.status).toEqual({ kind: 'not_refreshed', reason: 'unsupported', count: 1 })
})

test('incomplete inventory stops within its bounded preflight and never evaluates', async () => {
  const start = performance.now()
  const result = await refresh({ formulas: async () => ({ ...inventory, indexingComplete: false }), recalc: async () => { throw new Error('must not run') } }, session, request(), idle)
  expect(result.status.reason).toBe('inventory')
  expect(performance.now() - start).toBeLessThan(2000)
})
test('the existing 128-rectangle cap remains an explicit partial outcome', async () => {
  const cells = Array.from({ length: 129 }, (_, row) => ({ row, column: 1, formula: '=A1+2', value: 3 }))
  const result = await refresh({ formulas: async () => ({ ...inventory, cells }), recalc: async () => { throw new Error('must not run') } }, session, request(), idle)
  expect(result.status.reason).toBe('limit')
})
test('a workbook without formulas has nothing to refresh, whatever else the save changes', async () => {
  const cfg = request()
  cfg.sheetOps.push({ kind: 'add-sheet', sheetId: 'sheet-2', name: 'Sheet2' })
  const result = await refresh({ formulas: async () => ({ ...inventory, cells: [] }), recalc: async () => { throw new Error('must not run') } }, session, cfg, idle)
  expect(result.status).toEqual({ kind: 'refreshed', reason: 'complete', count: 0 })
})
test('an unreadable inventory does not stop a save that moves sheets', async () => {
  const access = { formulas: async () => { throw new Error('parse') }, recalc: async () => { throw new Error('must not run') } }
  const cfg = request()
  await expect(refresh(access, session, cfg, idle)).rejects.toThrow('parse')
  cfg.sheetOps.push({ kind: 'add-sheet', sheetId: 'sheet-2', name: 'Sheet2' })
  expect((await refresh(access, session, cfg, idle)).status.reason).toBe('structure')
})

const unused = async () => { throw new Error('must not run') }
test('what the editor holds is stored without asking the server, shared and array formulas included', async () => {
  const cfg = request()
  cfg.formulaValues.push({ sheetId: 'sheet', row: 0, column: 1, value: 'South' })
  const result = await refresh({ formulas: async () => ({ ...inventory, unsupported: true }), recalc: unused }, session, cfg, idle)
  expect(result.values).toEqual([{ sheetName: 'Data', cells: [{ row: 0, column: 1, value: 'South' }] }])
  expect(result.status).toEqual({ kind: 'refreshed', reason: 'complete', count: 0 })
})
test('a formula neither engine can calculate is reported, and the others are still stored', async () => {
  const cfg = request()
  cfg.formulaValues.push({ sheetId: 'sheet', row: 0, column: 1, value: 10 })
  const two = { ...inventory, cells: [...inventory.cells, { row: 1, column: 1, formula: '=NOSUCH(A1)', value: 3 }] }
  const result = await refresh({ formulas: async () => two, recalc: async args => {
    expect(args.reads).toHaveLength(1)
    return { cells: [{ ...cell, row: 1, formatted: '#NAME?', isError: true, value: { kind: 'error', value: '#NAME?' } }], cached: false }
  } }, session, cfg, idle)
  expect(result.values).toEqual([{ sheetName: 'Data', cells: [{ row: 0, column: 1, value: 10 }] }])
  expect(result.status).toEqual({ kind: 'not_refreshed', reason: 'unsupported', count: 1 })
})
test('a result the editor calculated from a kept one is asked of the server with it', async () => {
  const cfg = request()
  // B1 (=Rate*A1) is installed from the file's cache, so only C1 (=B1+1) comes from the editor, stale
  cfg.formulaValues.push({ sheetId: 'sheet', row: 0, column: 2, value: 11 })
  const chain = { ...inventory, cells: [{ row: 0, column: 1, formula: '=Rate*A1', value: 10 }, { row: 0, column: 2, formula: '=B1+1', value: 11 }] }
  const answer = (column: number, value: number) => ({ ...cell, column, formatted: String(value), number: value, value: { kind: 'number' as const, value } })
  const result = await refresh({ formulas: async () => chain, recalc: async args => {
    expect(args.reads).toHaveLength(2)
    return { cells: [answer(1, 20), answer(2, 21)], cached: false }
  } }, session, cfg, idle)
  expect(result.values[0]?.cells).toEqual([{ row: 0, column: 1, value: 20 }, { row: 0, column: 2, value: 21 }])
  expect(result.status.kind).toBe('refreshed')
})
test('a spill the file keeps is reported only when the save wrote something it reads', async () => {
  const spill = (formula: string) => ({ ...inventory, unsupported: true, cells: [{ row: 0, column: 2, formula, arrayRef: 'C1:C3', value: 1 }] })
  const run = async (formula: string, row: number, column: number) => {
    const cfg = request()
    cfg.edits = [{ sheetId: 'sheet', row, column, writeValue: true, value: 9 }]
    return (await refresh({ formulas: async () => spill(formula), recalc: unused }, session, cfg, idle)).status.kind
  }
  expect(await run('=SEQUENCE(3)', 5, 5)).toBe('refreshed')
  // typed into the spill itself, and into the cell the spill takes its size from
  expect(await run('=SEQUENCE(3)', 1, 2)).toBe('not_refreshed')
  expect(await run('=SEQUENCE(B1)', 0, 1)).toBe('not_refreshed')
  expect(await run('=SEQUENCE(B1)', 1, 1)).toBe('refreshed')
  // a formula typed to read the spill: the editor sends its result, which is what gets stored
  const cfg = request()
  cfg.edits = [{ sheetId: 'sheet', row: 0, column: 4, writeValue: true, value: null, formula: '=SUM(C1:C3)' }]
  cfg.formulaValues = [{ sheetId: 'sheet', row: 0, column: 4, value: 6 }]
  expect((await refresh({ formulas: async () => spill('=SEQUENCE(3)'), recalc: unused }, session, cfg, idle)).status.kind).toBe('refreshed')
})

test('a kept spill blocked in the file is reported when a cell that may have blocked it is cleared', async () => {
  // blocked, the file says it fills its own cell C1 alone
  const blocked = (formula: string) => ({ ...inventory, unsupported: true, cells: [{ row: 0, column: 2, formula, arrayRef: 'C1', value: '#SPILL!' }] })
  const status = async (formula: string, row: number, column: number, value: number | null) => {
    const cfg = request()
    cfg.edits = [{ sheetId: 'sheet', row, column, writeValue: true, value }]
    return (await refresh({ formulas: async () => blocked(formula), recalc: unused }, session, cfg, idle)).status.kind
  }
  expect(await status('=SEQUENCE(3)', 1, 2, null)).toBe('not_refreshed')
  // a value written there does not free it, nor does a cell it could not reach
  expect(await status('=SEQUENCE(3)', 1, 2, 7)).toBe('refreshed')
  expect(await status('=SEQUENCE(3)', 1, 0, null)).toBe('refreshed')
  // one cell is all an array formula that cannot spill ever fills
  expect(await status('=SUM(A1:A3*2)', 1, 2, null)).toBe('refreshed')
})

test('a kept result is reported when it lost its source through a spill or a shared formula', async () => {
  const run = async (inventory_: object, row: number, column: number) => {
    const cfg = request()
    cfg.edits = [{ sheetId: 'sheet', row, column, writeValue: true, value: 9 }]
    return (await refresh({ formulas: async () => ({ ...inventory, unsupported: true, ...inventory_ }), recalc: unused }, session, cfg, idle)).status.kind
  }
  const cells = [
    { row: 0, column: 2, formula: '=SEQUENCE(3)', arrayRef: 'C1:C3', value: 1 },
    { row: 0, column: 4, formula: '=SORT(C2:C3)', arrayRef: 'E1:E2', value: 2 },
  ]
  // a constant over the anchor empties the cells the other formula reads
  expect(await run({ cells }, 0, 2)).toBe('not_refreshed')
  // B1:B100 share =A1*2: the follower in B50 reads A50
  const sharedGroups = [{ si: 0, row: 0, column: 1, formula: '=A1*2', range: { startRow: 0, endRow: 99, startColumn: 1, endColumn: 1 } }]
  const shared = { cells: [{ row: 0, column: 1, formula: '=A1*2', value: 2 }], sharedGroups }
  expect(await run(shared, 49, 0)).toBe('not_refreshed')
  expect(await run(shared, 0, 5)).toBe('refreshed')
})

test('the save reads the rest while the host is still indexing, and only then asks again', async () => {
  const order: string[] = []
  let asks = 0
  await refresh({ formulas: async () => { order.push('formulas'); return { ...inventory, cells: [], indexingComplete: ++asks > 1 } }, recalc: unused }, session, request(), async () => { order.push('meanwhile') })
  expect(order).toEqual(['formulas', 'meanwhile', 'formulas'])
})

test('a kept spill that reads a running total is followed to the end', async () => {
  const total = Array.from({ length: 6 }, (_, row) => ({ row, column: 1, formula: row ? `=B${row}+A${row + 1}` : '=A1', value: 1 }))
  const cells = [...total, { row: 0, column: 4, formula: '=SORT(B1:B6)', arrayRef: 'E1:E6', value: 1 }]
  const cfg = request()
  cfg.edits = [{ sheetId: 'sheet', row: 9, column: 9, writeValue: true, value: 9 }]
  cfg.formulaValues = total.map(({ row, column, value }) => ({ sheetId: 'sheet', row, column, value }))
  const run = async () => (await refresh({ formulas: async () => ({ ...inventory, unsupported: true, cells }), recalc: unused }, session, cfg, idle)).status.kind
  expect(await run()).toBe('refreshed')
  // a formula that only reads a spill writes one cell; one that spills may fill what E1 sorts
  const typed = async (formula: string) => {
    cfg.edits = [{ sheetId: 'sheet', row: 0, column: 3, writeValue: true, value: null, formula }]
    cfg.formulaValues.push({ sheetId: 'sheet', row: 0, column: 3, value: 1 })
    return run()
  }
  expect(await typed('=SUM($A$9#)')).toBe('refreshed')
  expect(await typed('=SEQUENCE(9,9)')).toBe('not_refreshed')
  expect(await typed('=IFERROR(FILTER(A1:B9,A1:A9>0),"")')).toBe('not_refreshed')
  expect(await typed('=SUM(A9#)*SEQUENCE(3)')).toBe('not_refreshed')
})

// A1:A3 hold values; B3 is =A3+2, D1 reads it. Inserting a row above row 3 moves B3 to B4.
function moving() {
  const cfg = request()
  cfg.edits = []
  cfg.structuralOps.push({ sheetId: 'sheet', kind: 'insert-rows', index: 2, count: 1 })
  return cfg
}
const pair = { ...inventory, cells: [{ row: 2, column: 1, formula: '=A3+2', value: 3 }, { row: 0, column: 3, formula: '=B3*2', value: 6 }] }
test('the editor results are stored where a moved row ends up', async () => {
  const cfg = moving()
  cfg.formulaValues.push({ sheetId: 'sheet', row: 3, column: 1, value: 10 }, { sheetId: 'sheet', row: 0, column: 3, value: 20 })
  const result = await refresh({ formulas: async () => pair, recalc: unused }, session, cfg, idle)
  expect(result.values).toEqual([{ sheetName: 'Data', cells: [{ row: 3, column: 1, value: 10 }, { row: 0, column: 3, value: 20 }] }])
  expect(result.status).toEqual({ kind: 'refreshed', reason: 'complete', count: 0 })
  expect(result.rest).toBeUndefined()
})
test('a moved formula without a result, and the one that reads it, are asked of the written file', async () => {
  const cfg = moving()
  cfg.formulaValues.push({ sheetId: 'sheet', row: 0, column: 3, value: 6 })
  const result = await refresh({ formulas: async () => pair, recalc: unused }, session, cfg, idle)
  if (!result.rest) throw new Error('nothing left to ask')
  expect([...result.rest.values()].map(({ row, column, formula }) => ({ row, column, formula }))).toEqual([
    { row: 3, column: 1, formula: '=A4+2' }, { row: 0, column: 3, formula: '=B4*2' },
  ])
  const later = await complete({ recalc: async args => {
    expect(args.path).toBe('/s/written.xlsx')
    expect(args.edits).toEqual([])
    return { cells: [{ ...cell, row: 3 }, { ...cell, row: 0, column: 3, value: { kind: 'number', value: 20 } }], cached: false }
  } }, '/s/written.xlsx', result.rest)
  expect(later.values).toEqual([{ sheetName: 'Data', cells: [{ row: 3, column: 1, value: 10 }, { row: 0, column: 3, value: 20 }] }])
  expect(later.status).toEqual({ kind: 'refreshed', reason: 'complete', count: 0 })
})
test('a written file the server cannot calculate keeps the save and reports what is missing', async () => {
  const { rest } = await refresh({ formulas: async () => pair, recalc: unused }, session, moving(), idle)
  if (!rest) throw new Error('nothing left to ask')
  const result = await complete({ recalc: async () => { throw new Error('timeout') } }, '/s/written.xlsx', rest)
  expect(result).toEqual({ values: [], status: { kind: 'not_refreshed', reason: 'unsupported', count: 2 } })
})
test('a formula in a deleted row is not asked for, a copy of a shared one is', async () => {
  const cfg = moving()
  cfg.structuralOps = [{ sheetId: 'sheet', kind: 'remove-rows', index: 2, count: 1 }]
  const group = { ...inventory, unsupported: true, cells: [{ row: 2, column: 1, formula: '=A1+2', value: 3 }, { row: 4, column: 2, formula: '=A5+1', value: 1 }],
    sharedGroups: [{ si: 0, row: 4, column: 2, formula: '=A5+1', range: { startRow: 4, endRow: 5, startColumn: 2, endColumn: 2 } }] }
  const { rest } = await refresh({ formulas: async () => group, recalc: unused }, session, cfg, idle)
  if (!rest) throw new Error('nothing left to ask')
  expect([...rest.values()].map(({ row, formula }) => [row, formula])).toEqual([[3, '=A4+1'], [4, '=A5+1']])
})
test('moved array formulas and more than the server can answer are reported', async () => {
  const array = { ...inventory, unsupported: true, cells: [{ row: 2, column: 1, formula: '=A1:A2', value: 3, arrayRef: 'B3:B4' }] }
  const many = { ...inventory, cells: Array.from({ length: 129 }, (_, row) => ({ row, column: 1, formula: '=A1+2', value: 3 })) }
  for (const found of [array, many]) {
    const result = await refresh({ formulas: async () => found, recalc: unused }, session, moving(), idle)
    expect(result.status.reason).toBe('structure')
    expect(result.rest).toBeUndefined()
  }
})
