import { LocaleType, Quantity } from '@univerjs/core'
import { IFormulaRuntimeService, UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { describe, expect, it } from 'vitest'

import { createUniver } from '../src/renderer/create-univer'

const plugins = [UniverFormulaEnginePlugin, UniverSheetsPlugin, UniverSheetsFormulaPlugin]

describe('formula runtime by frame mode', () => {
  it('is absent in a read-only frame, which App must not ask for', () => {
    const { univer } = createUniver({ presets: [], plugins, locale: LocaleType.EN_US, locales: {}, readonly: true })
    expect(univer.__getInjector().get(IFormulaRuntimeService, Quantity.OPTIONAL)).toBeNull()
    univer.dispose()
  })
  it('is present in an editable frame', () => {
    const { univer } = createUniver({ presets: [], plugins, locale: LocaleType.EN_US, locales: {} })
    expect(univer.__getInjector().get(IFormulaRuntimeService, Quantity.OPTIONAL)).not.toBeNull()
    univer.dispose()
  })
})
