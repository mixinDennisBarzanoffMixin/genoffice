// @vitest-environment jsdom
import {
  BooleanNumber,
  CommandType,
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  RedoCommand,
  UndoCommand,
  Univer,
  UniverInstanceType,
  WrapStrategy,
  type IWorkbookData,
} from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { FontCache } from '@univerjs/engine-render'
import {
  ClearSelectionFormatCommand,
  SetRangeValuesMutation,
  UniverSheetsPlugin,
} from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsConditionalFormattingPlugin } from '@univerjs/sheets-conditional-formatting'
import '@univerjs/sheets-conditional-formatting/facade'
import { UniverDataValidationPlugin } from '@univerjs/data-validation'
import { UniverSheetsDataValidationPlugin } from '@univerjs/sheets-data-validation'
import '@univerjs/sheets-data-validation/facade'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { afterTask } from '../src/renderer/after-task'
import { overWholeRows, queriesStore } from '../src/renderer/queries-store'
import { writeRows, type RefreshRows } from '../src/renderer/refresh-rows'
import type { UniverRuntime } from '../src/renderer/univer-state'

const ROWS = 12_000
const FONT = { width: 8, fontBoundingBoxAscent: 12, fontBoundingBoxDescent: 3 }

let univer: Univer
beforeEach(() => {
  vi.spyOn(FontCache, 'getMeasureText').mockReturnValue(FONT as never)
})
afterEach(() => {
  univer.dispose()
  vi.restoreAllMocks()
})

function open(data: Partial<IWorkbookData['sheets'][string]> = {}) {
  univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverDataValidationPlugin)
  univer.registerPlugin(UniverSheetsDataValidationPlugin)
  univer.registerPlugin(UniverSheetsConditionalFormattingPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'book',
    sheetOrder: ['s'],
    sheets: {
      s: {
        id: 's',
        name: 'S',
        rowCount: ROWS + 10,
        columnCount: 5,
        defaultRowHeight: 20,
        defaultColumnWidth: 80,
        cellData: { 0: { 0: { v: 'old' } }, 9_000: { 1: { v: 'stale' } } },
        ...data,
      },
    },
  })
  // Undo works on the focused workbook.
  univer.__getInjector().get(IUniverInstanceService).focusUnit('book')
  const api = FUniver.newAPI(univer)
  const worksheet = api.getActiveWorkbook()!.getActiveSheet()
  const rows: RefreshRows = {
    runtime: { univer, univerAPI: api } as unknown as UniverRuntime,
    worksheet: worksheet as never,
    current: () => true,
    row: 0,
    column: 0,
    cells: Array.from({ length: ROWS }, (_, row) => [{ v: `name ${row}` }, { v: row }]),
    inserted: null,
    step: null,
    finish: () => undefined,
  }
  return {
    worksheet,
    rows,
    commands: univer.__getInjector().get(ICommandService),
    at: (row: number, column: number) => worksheet.getSheet().getCellRaw(row, column)?.v,
  }
}

describe('writeRows', () => {
  it('lands every row in parts, and one undo takes all of them back', async () => {
    const { rows, at, commands } = open()
    const finish = vi.fn()
    const done = writeRows({ ...rows, finish })
    await afterTask()
    expect(at(0, 0)).toBe('name 0')
    expect(at(ROWS - 1, 0)).toBeUndefined()
    expect(await done).toBe(true)
    expect(at(ROWS - 1, 0)).toBe(`name ${ROWS - 1}`)
    expect(finish).toHaveBeenCalledTimes(1)
    await commands.executeCommand(UndoCommand.id)
    expect([at(0, 0), at(9_000, 1), at(ROWS - 1, 0)]).toEqual(['old', 'stale', undefined])
    await commands.executeCommand(RedoCommand.id)
    expect([at(0, 0), at(9_000, 1)]).toEqual(['name 0', 9_000])
  })

  it('keeps what is typed meanwhile over a row still to come, as a step of its own', async () => {
    const { rows, at, commands, worksheet } = open()
    const done = writeRows(rows)
    worksheet.getRange(9_000, 1).setValue('typed')
    expect(at(9_000, 0)).toBe('name 9000')
    expect(at(0, 0)).toBe('old')
    await done
    expect(at(9_000, 1)).toBe('typed')
    await commands.executeCommand(UndoCommand.id)
    expect([at(9_000, 1), at(ROWS - 1, 1)]).toEqual([9_000, ROWS - 1])
    await commands.executeCommand(UndoCommand.id)
    expect([at(0, 0), at(9_000, 1), at(ROWS - 1, 1)]).toEqual(['old', 'stale', undefined])
  })

  it('writes the row of the active cell once it is selected, before an editor can open over it', async () => {
    const { rows, at, commands, worksheet } = open()
    worksheet.getRange(7_000, 1).activate()
    const done = writeRows(rows)
    expect([at(7_000, 1), at(7_001, 1), at(0, 0)]).toEqual([7_000, undefined, 'old'])
    worksheet.getRange(9_000, 1).activate()
    expect([at(9_000, 1), at(9_001, 1)]).toEqual([9_000, undefined])
    const written: string[] = []
    const watch = commands.onCommandExecuted((info) => {
      const params = info.params as { cellValue?: object } | undefined
      if (params?.cellValue) written.push(...Object.keys(params.cellValue))
    })
    await done
    watch.dispose()
    expect(written).not.toContain('7000')
    expect(written).not.toContain('9000')
    expect(written).toContain('9001')
    await commands.executeCommand(UndoCommand.id)
    expect([at(0, 0), at(9_000, 1), at(ROWS - 1, 1)]).toEqual(['old', 'stale', undefined])
  })

  it('writes the rest before everything is selected', async () => {
    const { rows, at, commands } = open()
    // The sheet UI's command, which takes its range from the cells.
    const all = { id: 'sheet.command.select-all', type: CommandType.COMMAND, handler: () => true }
    commands.registerCommand(all)
    const done = writeRows(rows)
    await afterTask()
    expect(at(ROWS - 1, 0)).toBeUndefined()
    await commands.executeCommand(all.id)
    expect(at(ROWS - 1, 0)).toBe(`name ${ROWS - 1}`)
    await done
  })

  it('recalculates the rows written ahead of a command that only formats', async () => {
    const { rows, commands, worksheet } = open()
    worksheet.getRange(0, 4).activate()
    const done = writeRows(rows)
    await afterTask()
    const triggers: unknown[] = []
    const watch = commands.beforeCommandExecuted((info) => {
      const params = info.params as { trigger?: string; cellValue?: object } | undefined
      if (
        info.id === SetRangeValuesMutation.id &&
        params?.cellValue &&
        ROWS - 1 in params.cellValue
      )
        triggers.push(params.trigger)
    })
    await commands.executeCommand(ClearSelectionFormatCommand.id)
    watch.dispose()
    // Univer's formulas skip a mutation triggered by the formatting command.
    expect(triggers).toEqual(['genoffice.command.land-refresh-rows'])
    await done
  })

  it('writes the rest before an undo or a row change runs', async () => {
    const { rows, at, commands, worksheet } = open()
    const done = writeRows(rows)
    await afterTask()
    worksheet.deleteRow(0)
    expect(at(ROWS - 2, 0)).toBe(`name ${ROWS - 1}`)
    await done
    expect(at(0, 0)).toBe('name 1')
    await commands.executeCommand(UndoCommand.id)
    await commands.executeCommand(UndoCommand.id)
    expect([at(0, 0), at(9_000, 1), at(ROWS - 1, 0)]).toEqual(['old', 'stale', undefined])
  })

  it('writes the rest before an action reads the cells it is about to write', async () => {
    const { rows, at } = open()
    const done = writeRows(rows)
    await afterTask()
    expect(at(ROWS - 1, 0)).toBeUndefined()
    expect(overWholeRows(() => at(ROWS - 1, 0))()).toBe(`name ${ROWS - 1}`)
    expect(await done).toBe(true)
    expect(queriesStore.rest).toBeNull()
  })

  it('gives inserted rows their styles, and undo leaves taking them out to the insert', async () => {
    const { rows, worksheet, commands, at } = open()
    const styles = { 0: { s: { bl: BooleanNumber.TRUE } }, 4: { s: { it: BooleanNumber.TRUE } } }
    await writeRows({
      ...rows,
      cells: rows.cells.slice(0, 4),
      inserted: { start: 2, end: 4, styles },
    })
    const style = (row: number, column: number) => worksheet.getRange(row, column).getCellStyle()
    expect([style(3, 0)?.bold, style(3, 4)?.italic, at(3, 0)]).toEqual([true, true, 'name 3'])
    expect(style(1, 0)?.bold).toBeFalsy()
    await commands.executeCommand(UndoCommand.id)
    expect([at(0, 0), at(1, 0), at(3, 0)]).toEqual(['old', undefined, 'name 3'])
  })

  it('stops when the workbook goes away in the middle, and says so', async () => {
    const { rows, at } = open()
    let here = true
    const finish = vi.fn()
    const done = writeRows({ ...rows, finish, current: () => here })
    await afterTask()
    here = false
    expect(await done).toBe(false)
    expect(at(0, 0)).toBe('name 0')
    expect(at(ROWS - 1, 0)).toBeUndefined()
    expect(finish).not.toHaveBeenCalled()
  })

  it('fits the rows that need it and no other', async () => {
    const { rows, worksheet } = open({
      cellData: {
        1: { 0: { v: 'a', s: { tb: WrapStrategy.WRAP } } },
        2: { 0: { v: 'a', s: { tb: WrapStrategy.WRAP } } },
      },
      rowData: { 2: { h: 33, ia: BooleanNumber.FALSE } },
    })
    const long = 'several words that do not fit on one line of it'
    await writeRows({ ...rows, cells: [[{ v: long }], [{ v: long }], [{ v: long }], [{ v: 'b' }]] })
    const sheet = worksheet.getSheet()
    expect(sheet.getRowHeight(0)).toBe(20)
    expect(sheet.getRowHeight(1)).toBe(40)
    expect(sheet.getRowHeight(2)).toBe(33)
    expect(sheet.getSnapshot().rowData[3]).toBeUndefined()
  })
})

describe('landed', () => {
  it('waits again for rows that began to land while it was settling', async () => {
    const order: string[] = []
    const land = (name: string) =>
      queriesStore.write(async () => {
        await afterTask()
        order.push(name)
      })
    void land('first')
    await queriesStore.landed(async () => {
      order.push('settled')
      if (order.length === 2) void land('second')
    })
    expect(order).toEqual(['first', 'settled', 'second', 'settled'])
  })
})
