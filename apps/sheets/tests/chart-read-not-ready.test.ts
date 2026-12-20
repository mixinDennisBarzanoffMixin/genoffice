import { describe, expect, it } from 'vitest'

import { readChartRangeVector } from '../src/renderer/univer-sync'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'

const values = [[500], [650], [720], [310]]

/// A one-sheet workbook whose grid answers `values`; only what the chart read touches.
function fixture(flags: { preloadComplete: boolean }) {
  const state = {
    formulaMode: true,
    flags,
    file: { sheets: [{ id: 's1', name: 'Sheet 1' }], visuals: [] },
    editJournal: { visualAdds: [] },
  } as unknown as LazyWorkbookState
  const sheet = {
    getSheetName: () => 'Sheet 1',
    getRange: () => ({ getRawValues: () => values }),
  }
  const runtime = {
    univerAPI: { getActiveWorkbook: () => ({ getSheetBySheetId: () => sheet }) },
  } as unknown as UniverRuntime
  return { state, runtime }
}

describe('readChartRangeVector while the full load fills the grid', () => {
  it('refuses to read cells that are not loaded yet', async () => {
    const { state, runtime } = fixture({ preloadComplete: false })
    await expect(readChartRangeVector(state, runtime, 'c1', "'Sheet 1'!$E$2:$E$5")).rejects.toThrow()
  })

  it('reads the vector once the load is complete', async () => {
    const { state, runtime } = fixture({ preloadComplete: true })
    const read = await readChartRangeVector(state, runtime, 'c1', "'Sheet 1'!$E$2:$E$5")
    expect(read.vector).toEqual([500, 650, 720, 310])
  })
})
