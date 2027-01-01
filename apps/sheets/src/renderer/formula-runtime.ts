import type { Univer } from '@univerjs/core'
import type { FUniver } from '@univerjs/core/facade'
import {
  BaseReferenceObject,
  BaseValueObject,
  IFormulaRuntimeService,
  NumberValueObject,
  type FunctionVariantType,
} from '@univerjs/engine-formula'

import { installFormulaCycles } from './formula-cycle'
import { installRecursion } from './formula-recursion'

// Coerce empty final values like Excel while preserving blanks during evaluation.
function coerce(value: FunctionVariantType) {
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

// Editable frames only: a read-only frame registers the engine without its runtime service.
export function installFormulaRuntime(univer: Univer) {
  const engine = univer.__getInjector().get(IFormulaRuntimeService)
  const write = engine.setRuntimeData.bind(engine)
  const cycles = installFormulaCycles(univer)
  const recursion = installRecursion(univer)
  engine.setRuntimeData = (value) => {
    const result = cycles.resolve(value)
    write(coerce(result))
  }
  return {
    snapshot: cycles.snapshot,
    restore: cycles.restore,
    dispose() {
      engine.setRuntimeData = write
      recursion.dispose()
      cycles.dispose()
    },
  }
}

export type WorkbookTransition = 'open' | 'saved'

export function replaceFormulaWorkbook<T>(
  api: Pick<FUniver, 'getActiveWorkbook'> | undefined,
  opts: { formula: ReturnType<typeof installFormulaRuntime> | null; reason: WorkbookTransition },
  load: () => T,
): T {
  const prior = opts.reason === 'saved' ? api?.getActiveWorkbook() : undefined
  const circles = prior ? opts.formula?.snapshot(prior.getId()) : undefined
  const loaded = load()
  const book = api?.getActiveWorkbook()
  if (book) opts.formula?.restore(book.getId(), circles)
  return loaded
}
