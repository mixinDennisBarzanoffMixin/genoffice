/**
 * One recalculation shares data between its formulas in two places, and
 * Univer lets one formula damage it for the next (wrong numbers, no error).
 *
 * The array of a referenced range is cached and handed to every formula that
 * reads the range. SORT sorts `getArrayValue()` in place, so every later
 * reader of B2:B4 sees it sorted. Callers get their own list of rows.
 *
 * Comparisons index cell values by sheet column and row. A computed array
 * (SORT, UNIQUE, TRANSPOSE... of anything) is labelled with the position of
 * the formula that made it, or one shifted out of it, so comparing it filed
 * its items as that column's cells. Only arrays read from a range use the
 * index.
 */
import { ArrayValueObject, BaseReferenceObject } from '@univerjs/engine-formula'

interface Internals {
  _values: unknown[][]
  _unitId: string
  _currentRow: number
  getArrayValue(): unknown[][]
  _batchOperatorValue(...args: unknown[]): void
}

interface Reference {
  toArrayValueObject(useCache?: boolean): ArrayValueObject
}

const array = ArrayValueObject.prototype as unknown as Internals
const reference = BaseReferenceObject.prototype as unknown as Reference
const compare = array._batchOperatorValue
const read = reference.toArrayValueObject
if (!compare || !read) throw new Error('Univer no longer has the array methods patched here')

const ranges = new WeakSet<object>()

array.getArrayValue = function (this: Internals) {
  return this._values.slice()
}

reference.toArrayValueObject = function (this: Reference, useCache) {
  const value = read.call(this, useCache)
  ranges.add(value)
  return value
}

array._batchOperatorValue = function (this: Internals, ...args) {
  if (ranges.has(this)) return compare.apply(this, args)
  const { _unitId: unit, _currentRow: row } = this
  // No unit and no row: the index is neither read nor kept for any sheet.
  this._unitId = ''
  this._currentRow = -1
  compare.apply(this, args)
  this._unitId = unit
  this._currentRow = row
}
