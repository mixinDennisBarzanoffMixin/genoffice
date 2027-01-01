import { CellValueType, type ICellData, type IRange, type Worksheet } from '@univerjs/core'
import { describe, expect, it, vi } from 'vitest'

import { buildCopyAsync, buildCopySync, type CopyHook } from '../src/renderer/clipboard-copy'
import { clipboardField, plainTextFromCells } from '../src/renderer/clipboard-tsv'
import { numericLike, numfmtParsed } from '../src/renderer/long-text-render'

function fakeSheet(
  cells: Record<string, { raw?: ICellData; view?: ICellData }>,
  merges: IRange[] = [],
): Worksheet {
  return {
    getMergeData: () => merges,
    getColumnStyle: () => null,
    getRowStyle: () => null,
    getRowHeight: () => 20,
    getCellRaw: (r: number, c: number) => cells[`${r}:${c}`]?.raw ?? null,
    getCell: (r: number, c: number) => cells[`${r}:${c}`]?.view ?? cells[`${r}:${c}`]?.raw ?? null,
    getComposedCellStyleByCellData: (_r: number, _c: number, cell: ICellData | null) =>
      cell && cell.s === 'bold' ? { bl: 1 } : {},
  } as unknown as Worksheet
}

describe('clipboard TSV serialization', () => {
  it('booleans copy as TRUE/FALSE, not 1/0', () => {
    expect(clipboardField({ v: 1, t: CellValueType.BOOLEAN })).toBe('TRUE')
    expect(clipboardField({ v: 0, t: CellValueType.BOOLEAN })).toBe('FALSE')
  })

  it('serializes empty booleans as empty, not FALSE or TRUE', () => {
    expect(clipboardField({ v: null, t: CellValueType.BOOLEAN })).toBe('')
    expect(clipboardField({ v: undefined, t: CellValueType.BOOLEAN })).toBe('')
    expect(clipboardField({ v: '', t: CellValueType.BOOLEAN })).toBe('')
  })

  it('prefers the formatted display text', () => {
    expect(clipboardField({ v: 44614, displayV: '2/22/2022' })).toBe('2/22/2022')
  })

  it('quotes fields with embedded newlines and normalizes \\r to \\n', () => {
    expect(clipboardField({ v: 'greater \r\rthan' })).toBe('"greater \n\nthan"')
    expect(clipboardField({ v: 'a\r\rb' })).toBe('"a\n\nb"')
    expect(clipboardField({ v: 'a\r\nb' })).toBe('"a\nb"')
    expect(clipboardField({ v: 'a\tb' })).toBe('"a\tb"')
    expect(clipboardField({ v: 'say "hi"' })).toBe('"say ""hi"""')
    expect(clipboardField({ v: 'plain' })).toBe('plain')
  })

  it('keeps significant trailing newlines (quoted) instead of stripping them', () => {
    expect(clipboardField({ v: 'a\n' })).toBe('"a\n"')
    expect(clipboardField({ v: 'a\r\n' })).toBe('"a\n"')
    expect(clipboardField({ v: 'plain' })).toBe('plain')
  })

  it('assembles rows with empty fields for missing cells (no column drift)', () => {
    const cells: Record<string, { v: string }> = { '0:0': { v: 'a' }, '0:2': { v: 'c' } }
    const plain = plainTextFromCells([0, 1], [0, 1, 2], (row, column) => cells[`${row}:${column}`])
    expect(plain).toBe('a\t\tc\n\t\t')
  })

  it('skips filtered rows and preserves merged spans, formulas, styles, and escaped HTML', () => {
    const sheet = fakeSheet(
      {
        '0:0': { raw: { v: 'A & <B>', s: 'bold' } },
        '0:1': { raw: { f: '=C1*2', v: 42 }, view: { v: '$42.00' } },
        '1:0': { raw: { v: 'filtered-out' } },
        '2:0': { raw: { v: 'merged' } },
      },
      [{ startRow: 2, endRow: 2, startColumn: 0, endColumn: 1 }],
    )
    const after = vi.fn()
    const hooks: CopyHook[] = [
      {
        id: 'default',
        isDefaultHook: true,
        onCopyColumn: () => ({ width: '88' }),
        onCopyCellStyle: (_r, _c, rowSpan, colSpan) =>
          rowSpan || colSpan ? { rowspan: `${rowSpan ?? 1}`, colspan: `${colSpan ?? 1}` } : null,
        getFilteredOutRows: () => [1],
        onAfterCopy: after,
      },
    ]
    const range: IRange = { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 }
    const result = buildCopySync(sheet, 'u1', 's1', range, hooks, 'COPY')
    expect(result.discreteRange).toEqual({ rows: [0, 2], cols: [0, 1] })
    expect(result.plain).toBe('A & <B>\t$42.00\nmerged\t')
    expect(result.html).toContain('A &amp; &lt;B&gt;')
    expect(result.html).toContain('font-weight:bold')
    expect(result.html).toContain('colspan="2"')
    expect(result.html).not.toContain('filtered-out')
    expect(result.matrixFragment.getValue(0, 1)?.f).toBe('=C1*2')
    expect(after).toHaveBeenCalledTimes(1)
  })

  it('aborts an in-flight async copy cleanly when superseded and still calls onAfterCopy', async () => {
    const sheet = fakeSheet({})
    const after = vi.fn()
    const hooks: CopyHook[] = [{ id: 'default', isDefaultHook: true, onAfterCopy: after }]
    let current = true
    const originalNow = performance.now.bind(performance)
    let ticks = 0
    const spy = vi.spyOn(performance, 'now').mockImplementation(() => {
      ticks += 20
      return originalNow() + ticks
    })
    try {
      const range: IRange = { startRow: 0, endRow: 600, startColumn: 0, endColumn: 0 }
      const promise = buildCopyAsync(sheet, 'u1', 's1', range, hooks, 'COPY', () => {
        const keep = current
        current = false
        return keep
      })
      expect(await promise).toBeNull()
      expect(after).toHaveBeenCalledTimes(1)
    } finally {
      spy.mockRestore()
    }
  })

  it('fast-filters non-numeric strings without dropping real dates or formatted numbers', () => {
    expect(numericLike('ACC-316760-East')).toBe(false)
    expect(numericLike('Item 2 9e3779b9')).toBe(false)
    expect(numericLike('Monday')).toBe(false)
    expect(numfmtParsed('2024-01-15')?.z).toBe('yyyy-mm-dd')
    expect(numfmtParsed('Jan 15, 2024')?.z).toBe('mmm d, yyyy')
    expect(numericLike('$1,000.00')).toBe(true)
    expect(numericLike('12:30 PM')).toBe(true)
    expect(numericLike('€500')).toBe(true)
  })
})
