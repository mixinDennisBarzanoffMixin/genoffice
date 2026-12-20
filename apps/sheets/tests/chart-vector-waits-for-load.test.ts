import { describe, expect, it, vi } from 'vitest'

import { startFullLoad } from '../src/renderer/full-load'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'
import { readChartVector } from '../src/renderer/visual-edit-sync'
import type { VisualSyncContext } from '../src/renderer/visual-edit-sync'

const hold = vi.hoisted(() => ({ finish: () => {}, state: null as LazyWorkbookState | null }))

vi.mock('../src/renderer/univer-sync', async (original) => ({
  ...(await original<typeof import('../src/renderer/univer-sync')>()),
  preloadEntireWorkbook: () =>
    new Promise<void>((resolve) => {
      hold.finish = () => {
        hold.state!.flags.preloadComplete = true
        resolve()
      }
    }),
}))

describe('readChartVector on a cold open', () => {
  it('reads the grid only after the running full load has filled it', async () => {
    const sheet = {
      getSheetName: () => 'Sheet 1',
      getRange: () => ({ getRawValues: () => (hold.state!.flags.preloadComplete ? [[500], [650]] : [[null], [null]]) }),
    }
    const state = {
      formulaMode: true,
      flags: { preloadComplete: false },
      file: { sheets: [{ id: 's1', name: 'Sheet 1' }], visuals: [] },
      editJournal: { visualAdds: [] },
    } as unknown as LazyWorkbookState
    hold.state = state
    const runtime = {
      univerAPI: { getActiveWorkbook: () => ({ getSheetBySheetId: () => sheet }) },
    } as unknown as UniverRuntime
    const ctx = {
      lazyWorkbookRef: { current: state },
      univerRef: { current: runtime },
    } as unknown as VisualSyncContext

    void startFullLoad(runtime, ctx.lazyWorkbookRef, () => undefined)
    const read = readChartVector(ctx, 'c1', "'Sheet 1'!$E$2:$E$3")
    await new Promise((resolve) => setTimeout(resolve, 20))
    hold.finish()
    expect((await read).vector).toEqual([500, 650])
  })
})
