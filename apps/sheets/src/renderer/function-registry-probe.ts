/**
 * Wires the keep-cached-value decision to the live Univer function registry.
 *
 * A file formula calling a function the engine lacks recalculates to #NAME?,
 * and when the author wrapped the call (IFERROR/ISERROR/IFNA/IFS/CHOOSE) the
 * error is swallowed into the fallback literal — a wrong number where the
 * file's cached <v> holds Excel's true result. The registry is the source of
 * truth for "implemented": builtins, plus every executor the app registers
 * itself (CELL, RATE, MINIFS/MAXIFS overrides), all land there.
 */
import { IUniverInstanceService, UniverInstanceType } from '@univerjs/core'
import {
  FUNCTION_NAMES_MATH,
  IDefinedNamesService,
  IFunctionService,
  type IDefinedNamesServiceParam,
} from '@univerjs/engine-formula'

import { forgetFormulaVerdicts, setSupportedFunctionProbe } from './univer-sync'
import type { UniverRuntime } from './univer-state'

/// The engine registers every builtin in one batch at its plugin's onReady;
/// SUM being visible means the batch has landed. onReady may run after this
/// installer — and after the app's own CELL / RATE / MINIFS executors, so a
/// non-empty registry is not a complete one.
const BUILTIN_SENTINEL = FUNCTION_NAMES_MATH.SUM

const WORKBOOK_SCOPE = 'AllDefaultWorkbook'

/// Null for a name that a sheet has for itself: Univer takes the same one for all sheets.
function definitions(names: readonly IDefinedNamesServiceParam[]): Map<string, string | null> {
  const texts = new Map<string, string | null>()
  for (const { name, formulaOrRefString, localSheetId } of names) {
    const key = name.toLowerCase()
    const alone = localSheetId === WORKBOOK_SCOPE && !texts.has(key)
    texts.set(key, alone ? formulaOrRefString : null)
  }
  return texts
}

export function installSupportedFunctionProbe(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const functionService = injector.get(IFunctionService)
  const names = injector.get(IDefinedNamesService)
  const instances = injector.get(IUniverInstanceService)
  let known: { readonly from: object; readonly texts: ReadonlyMap<string, string | null> } | null =
    null
  const definition = (name: string): string | null => {
    const unit = instances.getCurrentUnitOfType(UniverInstanceType.UNIVER_SHEET)
    const from = unit && names.getDefinedNameMap(unit.getUnitId())
    if (!from) return null
    if (known?.from !== from) known = { from, texts: definitions(Object.values(from)) }
    return known.texts.get(name.toLowerCase()) ?? null
  }
  const changes = names.update$.subscribe(() => {
    known = null
    forgetFormulaVerdicts()
  })
  setSupportedFunctionProbe({
    ready: () => functionService.hasExecutor(BUILTIN_SENTINEL),
    supports: (name) => functionService.hasExecutor(name),
    definition,
  })
  return {
    dispose() {
      changes.unsubscribe()
      setSupportedFunctionProbe(null)
    },
  }
}
