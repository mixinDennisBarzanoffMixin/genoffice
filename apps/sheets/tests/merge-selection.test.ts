import { describe, expect, it } from 'vitest'
import type { IRange } from '@univerjs/core'
import { coverMerges } from '../src/renderer/merge-selection'

const range = (startRow: number, startColumn: number, endRow: number, endColumn: number) => ({
  startRow,
  startColumn,
  endRow,
  endColumn,
})
const touching = (merges: IRange[]) => (at: IRange) =>
  merges.filter(
    (m) =>
      m.startRow <= at.endRow &&
      m.endRow >= at.startRow &&
      m.startColumn <= at.endColumn &&
      m.endColumn >= at.startColumn,
  )

describe('coverMerges', () => {
  // E5:F6
  const merge = range(4, 4, 5, 5)

  it('grows a cell of a merge to the whole merge', () => {
    expect(coverMerges(range(5, 5, 5, 5), touching([merge]))).toEqual(merge)
  })

  it('follows a merge pulled in by another', () => {
    // D4:E5 clips E5:F6, which then reaches into F6:G7
    expect(coverMerges(range(3, 3, 4, 4), touching([merge, range(5, 5, 6, 6)]))).toEqual(
      range(3, 3, 6, 6),
    )
  })

  it('keeps a range no merge reaches outside of', () => {
    const at = range(0, 0, 1, 1)
    expect(coverMerges(at, touching([merge]))).toBe(at)
  })
})
