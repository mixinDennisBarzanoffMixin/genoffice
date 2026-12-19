import { ObjectMatrix, type ICellData } from '@univerjs/core'
import {
  ArrayValueObject,
  ErrorType,
  ErrorValueObject,
  NullValueObject,
  NumberValueObject,
  RangeReferenceObject,
  StringValueObject,
} from '@univerjs/engine-formula'
import { describe, expect, it } from 'vitest'

import { coerceNullResult } from '../src/renderer/formula-null-result'

function reference(value: number | null, end: number) {
  const ref = new RangeReferenceObject({ startRow: 2, endRow: end, startColumn: 1, endColumn: 1 })
  ref.setDefaultUnitId('book')
  ref.setDefaultSheetId('data')
  ref.setUnitData({
    book: {
      data: {
        rowCount: 20,
        columnCount: 10,
        rowData: {},
        columnData: {},
        cellData: new ObjectMatrix<ICellData>({ 2: { 1: { v: value } } }),
      },
    },
  })
  return ref
}

describe('coerceNullResult', () => {
  it('turns a scalar null result into 0', () => {
    const result = coerceNullResult(NullValueObject.create())
    expect(result).toBeInstanceOf(NumberValueObject)
    expect(result).toEqual(NumberValueObject.create(0))
  })

  // `=Sheet2!B3` where B3 holds no value: Excel shows 0 (serial 0 under a
  // date format renders 1900/1/0), a NullValueObject root left the cell
  // blank.
  it('turns a single-cell reference resolving to an empty cell into 0', () => {
    class BlankReference extends RangeReferenceObject {
      override getFirstCell() {
        return NullValueObject.create()
      }
    }
    const result = coerceNullResult(
      new BlankReference({ startRow: 2, endRow: 2, startColumn: 1, endColumn: 1 }),
    )
    expect(result).toEqual(NumberValueObject.create(0))
  })

  it('leaves multi-cell and value-bearing references alone', () => {
    const multi = reference(null, 4)
    expect(coerceNullResult(multi)).toBe(multi)
    const filled = reference(7, 2)
    expect(coerceNullResult(filled)).toBe(filled)
  })

  it('leaves real values, errors, arrays, and references alone', () => {
    const number = NumberValueObject.create(42)
    expect(coerceNullResult(number)).toBe(number)
    const text = StringValueObject.create('NA')
    expect(coerceNullResult(text)).toBe(text)
    const error = ErrorValueObject.create(ErrorType.DIV_BY_ZERO)
    expect(coerceNullResult(error)).toBe(error)
    const array = ArrayValueObject.createByArray([[null, 1]])
    expect(coerceNullResult(array)).toBe(array)
    expect(coerceNullResult(null)).toBe(null)
    expect(coerceNullResult(undefined)).toBe(undefined)
  })
})
