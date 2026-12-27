/**
 * A save sends what the grid's engine holds for every formula, and the file
 * stores it. So it has to wait for the results of the newest edit, also when
 * their calculation has not started: the stream hold vetoes the kick-off while
 * file chunks land, and Univer's own wait gives up after 500 ms of that.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import {
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  Univer,
  UniverInstanceType,
  type IObjectMatrixPrimitiveType,
  type ICellData,
  type Workbook,
} from '@univerjs/core'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import {
  FormulaCalculationSessionService,
  IRegisterFunctionService,
  UniverSheetsFormulaPlugin,
} from '@univerjs/sheets-formula'
import { createEditJournal, recordSetRangeValues } from '../src/renderer/edit-journal'
import { installFormulaStreamHold, noteFormulaStreamChunk } from '../src/renderer/formula-stream-hold'
import { handleSave, type SaveContext } from '../src/renderer/save-actions'

const saveWorkbookEdits = vi.fn()
const limit = vi.hoisted(() => ({ ms: 30_000 }))
vi.mock('../src/renderer/formula-settle', async (original) => ({
  ...(await original<object>()),
  get FORMULA_SETTLE_TIMEOUT_MS() {
    return limit.ms
  },
}))

const sheet = (id: string, name: string) => ({
  id,
  name,
  rowCount: 10,
  columnCount: 8,
  cellData: {},
})

let univer: Univer

beforeEach(() => {
  limit.ms = 30_000
  saveWorkbookEdits.mockReset()
  saveWorkbookEdits.mockResolvedValue({
    canceled: false,
    file: { sessionId: '22222222-2222-4222-8222-222222222222', path: '/tmp/a.xlsx', sheets: [] },
    formulaCache: { kind: 'refreshed', reason: 'complete', count: 0 },
  })
  ;(globalThis as unknown as { window: unknown }).window = { desktopApi: { saveWorkbookEdits } }
})

afterEach(() => univer.dispose())

const settled = () => new Promise((resolve) => setTimeout(resolve, 1500))

const model = () =>
  univer.__getInjector().get(IUniverInstanceService).getUnit<Workbook>('wb')!

function put(subUnitId: string, value: IObjectMatrixPrimitiveType<ICellData>) {
  return univer
    .__getInjector()
    .get(ICommandService)
    .executeCommand('sheet.command.set-range-values', {
      unitId: 'wb',
      subUnitId,
      range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 7 },
      value,
    })
}

function slow() {
  univer
    .__getInjector()
    .get(IRegisterFunctionService)
    .registerAsyncFunction({
      name: 'SLOW',
      description: 'slow',
      func: (async (input: number) => {
        await new Promise((resolve) => setTimeout(resolve, 1500))
        return input * 100
      }) as never,
    })
}

/** What the save reads of the editor, over a real engine. */
function editor() {
  return {
    univer,
    univerAPI: {
      getActiveWorkbook: () => ({
        getId: () => 'wb',
        isCellEditing: () => false,
        getActiveSheet: () => null,
        getSheets: () =>
          model()
            .getSheets()
            .map((found) => ({
              getSheetId: () => found.getSheetId(),
              getSheetName: () => found.getName(),
              getSheet: () => found,
            })),
      }),
      getFormula: () => ({
        onCalculationResultApplied: (timeout: number) =>
          univer.__getInjector().get(FormulaCalculationSessionService).waitForLatestApplied(timeout),
      }),
    },
  }
}

/** A1 is read by a chain on its own sheet and by a formula on another one. */
async function open() {
  univer = new Univer({ logLevel: LogLevel.ERROR, locale: LocaleType.EN_US, locales: {} })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['one', 'two'],
    styles: {},
    sheets: { one: sheet('one', 'One'), two: sheet('two', 'Two') },
  })
  const runtime = editor()
  installFormulaStreamHold(runtime as never)
  await put('one', { 0: { 0: { v: 3 }, 1: { f: '=A1*2' }, 2: { f: '=B1+1' }, 3: { f: '=C1*10' } } })
  await put('two', { 0: { 0: { f: '=One!D1+1' } } })
  await settled()
  return runtime
}

/** Types into A1 and saves at once; answers with the formula results the save sent. */
async function typeAndSave(runtime: Awaited<ReturnType<typeof open>>, value: number) {
  const journal = createEditJournal()
  await put('one', { 0: { 0: { v: value } } })
  recordSetRangeValues(journal, 'one', { 0: { 0: { v: value } } })
  const state = {
    editJournal: journal,
    formulaMode: true,
    recalc: { timer: null, generation: 0, failed: false, formulaCells: new Map(), overlay: new Map() },
    flags: { preloadComplete: true },
    mergedSheets: new Set(['one', 'two']),
    pivotDefinitions: new Map(),
    sheetProtectedRanges: new Map(),
    file: { sessionId: '11111111-1111-4111-8111-111111111111', path: '/tmp/a.xlsx', sheets: [] },
  }
  const ctx: SaveContext = {
    univerRef: { current: runtime as never },
    lazyWorkbookRef: { current: state } as never,
    stashViewRestore: () => {},
    setMessage: () => {},
    openLazyWorkbook: async () => true,
    adoptSavedSession: () => {},
    readCells: (addresses, sheetId) => {
      const found = model().getSheetBySheetId(sheetId)!
      return Object.fromEntries(
        addresses.map((address) => {
          const column = address.charCodeAt(0) - 'A'.charCodeAt(0)
          const value = found.getCellRaw(Number(address.slice(1)) - 1, column)?.v as number
          return [address, { value, rawValue: value }]
        }),
      )
    },
  }
  await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
  return saveWorkbookEdits.mock.calls[0]![0].formulaValues.flatMap(
    (cell: { value: unknown }) => cell.value,
  )
}

describe('a save right after an edit', () => {
  it('sends the new results when the calculation is held for streamed chunks', async () => {
    const runtime = await open()
    noteFormulaStreamChunk()
    await expect(typeAndSave(runtime, 4)).resolves.toEqual([8, 9, 90, 91])
  })

  it('sends the new results when the calculation has only to be waited out', async () => {
    const runtime = await open()
    await expect(typeAndSave(runtime, 5)).resolves.toEqual([10, 11, 110, 111])
  })

  it('sends the new results when a slow formula was still calculating at the edit', async () => {
    const runtime = await open()
    slow()
    await put('one', { 0: { 4: { f: '=SLOW(A1)' } } })
    await new Promise((resolve) => setTimeout(resolve, 400))
    await expect(typeAndSave(runtime, 6)).resolves.toEqual([12, 13, 130, 600, 131])
  })

  it('sends no results when they do not arrive in time, so the server answers for them', async () => {
    const runtime = await open()
    slow()
    await put('one', { 0: { 4: { f: '=SLOW(A1)' } } })
    limit.ms = 200
    await expect(typeAndSave(runtime, 7)).resolves.toEqual([])
  })
})
