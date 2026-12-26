import { describe, expect, it } from 'vitest'
import type { CellState } from '@genoffice/xlsx-gateway/domain/workbook.types'
import {
  engineFormulaValues,
  formulaTargetsFromOps,
} from '../src/renderer/formula-values'

const reader =
  (cells: Record<string, Record<string, CellState>>) => (addresses: string[], sheetId: string) => {
    const sheet = cells[sheetId]
    if (!sheet) throw new Error(`no sheet ${sheetId}`)
    return Object.fromEntries(addresses.filter((a) => a in sheet).map((a) => [a, sheet[a]!]))
  }

describe('formulaTargetsFromOps', () => {
  it('keeps only set_formula ops, once per cell', () => {
    const ops = [
      { op: 'set_cell', sheetId: 's1', address: 'A1', value: 5 },
      { op: 'set_formula', sheetId: 's1', address: 'B1', formula: '=A1*2' },
      { op: 'set_formula', sheetId: 's1', address: 'B1', formula: '=A1*3' },
      { op: 'set_formula', sheetId: 's1', address: 'C1', formula: 'A1' },
    ]
    expect(formulaTargetsFromOps(ops)).toEqual([{ sheetId: 's1', address: 'B1' }])
  })
})

describe('engineFormulaValues', () => {
  /// The model slice it walks: one sheet's cells by row and column.
  const book = (cells: [number, number, { f?: string; si?: string; v?: unknown }][]) =>
    ({
      getSheets: () => [
        {
          getSheetId: () => 's1',
          getSheet: () => ({
            getCellMatrix: () => ({
              forValue: (visit: (row: number, column: number, cell: unknown) => void) =>
                cells.forEach(([row, column, cell]) => visit(row, column, cell)),
            }),
          }),
        },
      ],
    }) as never

  it('reads every formula cell, shared followers included, and no plain one', () => {
    const read = reader({
      s1: { A1: { value: 'South', rawValue: 'South' }, A2: { value: '7', rawValue: 7 } },
    })
    expect(
      engineFormulaValues(
        book([
          [0, 0, { f: '=FILTER(B1:B2,TRUE)' }],
          [1, 0, { si: 'x1' }],
          [2, 0, { v: 1 }],
        ]),
        read,
      ),
    ).toEqual([
      { sheetId: 's1', row: 0, column: 0, value: 'South' },
      { sheetId: 's1', row: 1, column: 0, value: 7 },
    ])
  })

  it('leaves out what the editor could not compute, so the save reports it', () => {
    const read = reader({
      s1: {
        A1: { value: '#NAME?', rawValue: '#NAME?' },
        A2: { value: 12, rawValue: '#VALUE!' },
        A3: { value: '#DIV/0!', rawValue: '#DIV/0!' },
        A4: { value: 'hidden' },
      },
    })
    const cells = [0, 1, 2, 3].map(
      (row) => [row, 0, { f: '=X()' }] as [number, number, { f: string }],
    )
    expect(engineFormulaValues(book(cells), read)).toEqual([
      { sheetId: 's1', row: 2, column: 0, value: { error: '#DIV/0!' } },
    ])
  })
})
