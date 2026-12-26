import { LocaleType, LogLevel, Univer, UniverInstanceType, type IWorkbookData } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'

import { installFormulaRuntime } from '../src/renderer/formula-runtime'
import { installSharedArraysFix } from '../src/renderer/formula-shared-arrays'

export function workbook(data: Partial<IWorkbookData>) {
  const univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, data)
  const runtime = installFormulaRuntime(univer)
  const arrays = installSharedArraysFix()
  const api = FUniver.newAPI(univer)
  return {
    univer,
    api,
    runtime,
    recalc: (edit: () => void) =>
      new Promise<void>((resolve) => {
        const listener = api.getFormula().calculationEnd(() => {
          listener.dispose()
          resolve()
        })
        edit()
      }),
    dispose() {
      arrays.dispose()
      runtime.dispose()
      univer.dispose()
    },
  }
}
