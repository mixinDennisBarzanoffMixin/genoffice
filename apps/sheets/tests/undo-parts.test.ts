// @vitest-environment jsdom
import {
  CommandType,
  ICommandService,
  IUndoRedoService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  RedoCommand,
  UndoCommand,
  Univer,
  UniverInstanceType,
  type IMutationInfo,
} from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import {
  RemoveRowMutation,
  SetRangeValuesMutation,
  SetSelectionsOperation,
  UniverSheetsPlugin,
} from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { queriesStore } from '../src/renderer/queries-store'
import { installUndoParts, isUndoMutation } from '../src/renderer/undo-parts'
import type { UniverRuntime } from '../src/renderer/univer-state'

const ROWS = 20_000
const FAILING = 'test.mutation.failing'

let univer: Univer
beforeEach(() => {
  // Every part is over its time at once, so each writes as little as it can.
  let now = 0
  vi.spyOn(performance, 'now').mockImplementation(() => (now += 1_000))
  univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.SILENT })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'book',
    sheetOrder: ['s'],
    sheets: { s: { id: 's', name: 'S', rowCount: ROWS, columnCount: 5, cellData: {} } },
  })
  // Undo works on the focused workbook.
  univer.__getInjector().get(IUniverInstanceService).focusUnit('book')
})
afterEach(() => {
  univer.dispose()
  vi.restoreAllMocks()
})

function open(onDone?: Parameters<typeof installUndoParts>[2]) {
  const injector = univer.__getInjector()
  const commands = injector.get(ICommandService)
  const history = injector.get(IUndoRedoService)
  const api = FUniver.newAPI(univer)
  const worksheet = api.getActiveWorkbook()!.getActiveSheet()
  installUndoParts({ univer, univerAPI: api } as unknown as UniverRuntime, () => true, onDone)
  const ids = { unitId: 'book', subUnitId: 's' }
  const column = (word: string): IMutationInfo => ({
    id: SetRangeValuesMutation.id,
    params: {
      ...ids,
      options: {},
      cellValue: Object.fromEntries(
        Array.from({ length: ROWS }, (_, row) => [row, { 0: { v: word } }]),
      ),
    },
  })
  /** Writes a word in every row, as one step. */
  const fill = (word: string, was: string, more: IMutationInfo[] = []) => {
    const redo = column(word)
    commands.syncExecuteCommand(redo.id, redo.params)
    history.pushUndoRedo({
      unitID: 'book',
      undoMutations: [column(was), ...more],
      redoMutations: [redo],
    })
  }
  const at = (row: number) => worksheet.getSheet().getCellRaw(row, 0)?.v
  return {
    fill,
    ids,
    commands,
    history,
    worksheet,
    column: () => [at(0), at(ROWS / 2), at(ROWS - 1)],
    whole: () => queriesStore.landed(() => Promise.resolve()),
  }
}

describe('a large undo', () => {
  it('goes in parts, and a command meanwhile finds all of it done', async () => {
    const { fill, commands, column, worksheet, whole } = open()
    fill('new', 'old')
    await commands.executeCommand(UndoCommand.id)
    expect(column()).toEqual(['old', 'new', 'new'])
    worksheet.getRange(ROWS - 1, 0).setValue('typed')
    expect(column()).toEqual(['old', 'old', 'typed'])
    await whole()
    expect(column()).toEqual(['old', 'old', 'typed'])
  })

  it('lets a save wait for it and for what was pressed since, in order', async () => {
    const { fill, commands, column, whole } = open()
    fill('first', 'empty')
    fill('second', 'first')
    await commands.executeCommand(UndoCommand.id)
    await commands.executeCommand(UndoCommand.id)
    await commands.executeCommand(RedoCommand.id)
    expect(column()).toEqual(['first', 'second', 'second'])
    await whole()
    expect(column()).toEqual(['first', 'first', 'first'])
    await commands.executeCommand(RedoCommand.id)
    await whole()
    expect(column()).toEqual(['second', 'second', 'second'])
  })

  it('leaves what is selected meanwhile on its cell when rows above it go', async () => {
    const { fill, ids, commands, worksheet, whole } = open()
    const range = { startRow: 10, endRow: 109, startColumn: 0, endColumn: 4 }
    const selections = [{ range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }]
    const select = { id: SetSelectionsOperation.id, params: { ...ids, selections } }
    fill('second', 'first', [select])
    fill('new', 'old', [{ id: RemoveRowMutation.id, params: { ...ids, range } }, select])
    await commands.executeCommand(UndoCommand.id)
    await commands.executeCommand(UndoCommand.id)
    worksheet.getRange(500, 2).activate()
    await whole()
    expect(worksheet.getSelection()?.getCurrentCell()).toMatchObject({
      actualRow: 400,
      actualColumn: 2,
    })
  })

  it('stays to be undone again when a part of it fails', async () => {
    const { fill, commands, history, whole } = open()
    commands.registerCommand({ id: FAILING, type: CommandType.MUTATION, handler: () => false })
    fill('new', 'old', [{ id: FAILING, params: {} }])
    const step = history.pitchTopUndoElement()
    await commands.executeCommand(UndoCommand.id)
    expect(history.pitchTopUndoElement()).toBeNull()
    await whole()
    expect(history.pitchTopUndoElement()).toBe(step)
    expect(history.pitchTopRedoElement()).toBeNull()
  })

  it('ends with its workbook, and what was pressed since does not go to the next one', async () => {
    const { fill, ids, commands, history, whole } = open()
    const books = univer.__getInjector().get(IUniverInstanceService)
    const next = { unitID: 'next', undoMutations: [], redoMutations: [] }
    fill('new', 'old', [{ id: SetSelectionsOperation.id, params: { ...ids, selections: [] } }])
    const opened = new Promise<void>((resolve) =>
      commands.onCommandExecuted((info) => {
        // The last of the step: only the second undo is left.
        if (info.id !== SetSelectionsOperation.id) return
        queueMicrotask(() => {
          books.disposeUnit('book')
          univer.createUnit(UniverInstanceType.UNIVER_SHEET, { id: 'next' })
          books.focusUnit('next')
          history.pushUndoRedo(next)
          resolve()
        })
      }),
    )
    await commands.executeCommand(UndoCommand.id)
    await commands.executeCommand(UndoCommand.id)
    await opened
    await whole()
    expect(history.pitchTopUndoElement()).toBe(next)
  })

  it('marks undo mutation params and calls onDone only after each chunked step finishes', async () => {
    const done: { unit: string; undo: boolean }[] = []
    const { fill, ids, commands, whole } = open((item, undo) =>
      done.push({ unit: item.unitID, undo }),
    )
    const marker = { ...ids, range: { startRow: 10, endRow: 10, startColumn: 0, endColumn: 0 } }
    let seenUndo = false
    const dispose = commands.onCommandExecuted((info) => {
      if (info.id === RemoveRowMutation.id && info.params === marker) {
        seenUndo = isUndoMutation(info.params)
      }
    })
    fill('second', 'first')
    fill('new', 'old', [{ id: RemoveRowMutation.id, params: marker }])
    await commands.executeCommand(UndoCommand.id)
    await commands.executeCommand(UndoCommand.id)
    expect(done.length).toBeLessThan(2)
    await whole()
    dispose.dispose()
    expect(seenUndo).toBe(true)
    expect(isUndoMutation({ ...marker })).toBe(false)
    expect(done).toEqual([
      { unit: 'book', undo: true },
      { unit: 'book', undo: true },
    ])
  })
})
