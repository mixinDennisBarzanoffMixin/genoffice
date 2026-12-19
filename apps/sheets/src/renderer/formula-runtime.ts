import type { Univer } from '@univerjs/core'
import { IFormulaRuntimeService } from '@univerjs/engine-formula'

import { installFormulaCycles } from './formula-cycle'
import { coerceNullResult } from './formula-null-result'

export function installFormulaRuntime(univer: Univer, readonly: boolean) {
  const engine = univer.__getInjector().get(IFormulaRuntimeService)
  const write = engine.setRuntimeData.bind(engine)
  const cycles = installFormulaCycles(univer)
  engine.setRuntimeData = (value) => {
    const result = cycles.resolve(value)
    write(readonly ? result : coerceNullResult(result))
  }
  return {
    dispose() {
      engine.setRuntimeData = write
      cycles.dispose()
    },
  }
}
