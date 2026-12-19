/**
 * Empty-value formula results display as 0, like Excel.
 *
 * A bare `=H19` on a missing cell already shows 0: the root reference goes
 * through BaseReferenceObject.getFirstCell(), which maps a missing cell to
 * NumberValueObject(0). But an empty reference passed THROUGH a function
 * (IFERROR, IF, CHOOSE, SWITCH, …) arrives as a NullValueObject, is returned
 * as-is, and the runtime stores `v: null` — a blank cell where Excel shows 0.
 * A bare reference to a cell whose model value is null (a cleared cell, or a
 * `{ v: null }` install) has the same gap: getFirstCell finds the cell object,
 * skips the missing-cell 0, and yields NullValueObject.
 *
 * Coercing at the root keeps intermediate semantics intact: `=IFERROR(H19,
 * "NA")&""` still concatenates the emptiness to "" before the root ever sees
 * it, matching Excel.
 */
import {
  BaseReferenceObject,
  BaseValueObject,
  NumberValueObject,
  type FunctionVariantType,
} from '@univerjs/engine-formula'

export function coerceNullResult<T extends FunctionVariantType | null | undefined>(
  value: T,
): T | NumberValueObject {
  if (value instanceof BaseValueObject && !value.isArray() && value.isNull()) {
    return NumberValueObject.create(0)
  }
  if (value instanceof BaseReferenceObject) {
    const range = value.getRangePosition()
    if (
      range.startRow === range.endRow &&
      range.startColumn === range.endColumn &&
      value.getFirstCell().isNull()
    ) {
      return NumberValueObject.create(0)
    }
  }
  return value
}
