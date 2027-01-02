/**
 * Undoes and redoes a large step a part at a time, so that the page answers between the parts. The step leaves its
 * stack at once, and whatever else would read or change the sheet first has the rest of it done: to everything but
 * the eye it is taken back in one go. A second undo waits for its turn, and a save waits until all is done.
 */
import {
  CommandType,
  ICommandService,
  IUndoRedoService,
  IUniverInstanceService,
  RedoCommand,
  sequenceExecute,
  toDisposable,
  UndoCommand,
  type ICommand,
  type ICommandInfo,
  type IDisposable,
  type IExecutionOptions,
  type IMutationInfo,
  type IRange,
  type ISelectionCell,
  type IUndoRedoItem,
  type Workbook,
} from '@univerjs/core'
import {
  adjustRangeOnMutation,
  SetRangeValuesMutation,
  SetSelectionsOperation,
  SheetsSelectionsService,
  type IInsertRowMutationParams,
  type IRemoveRowsMutationParams,
  type ISetRangeValuesMutationParams,
  type ISetSelectionsOperationParams,
} from '@univerjs/sheets'
import { SetCellEditVisibleOperation } from '@univerjs/sheets-ui'
import { afterTask } from './after-task'
import { queriesStore } from './queries-store'
import { VIEWING } from './refresh-rows'
import { carriableSuffix } from './undo-carry'
import { journalSuppression, undoPayloadCells, type UniverRuntime } from './univer-state'

/** The most cells one mutation writes, and a step of no more is undone at once. */
const CELLS = 3_000
/** How long a part may take, if its mutations take as long as the one before them. */
const PART_MS = 200

const PART_COMMAND_ID = 'genoffice.command.undo-part'

type Cells = NonNullable<ISetRangeValuesMutationParams['cellValue']>
type Write = ISetRangeValuesMutationParams & { cellValue: Cells }

/** A mutation that writes cells and says nothing else, as one that can be joined with the next. */
function plain(task: IMutationInfo): Write | null {
  if (task.id !== SetRangeValuesMutation.id) return null
  const { unitId, subUnitId, cellValue, trigger, options, ...rest } =
    task.params as ISetRangeValuesMutationParams & { trigger?: string }
  // Univer's own undo of a write has empty options.
  const more = [...Object.keys(rest), ...Object.keys(options || {})]
  return cellValue && more.length === 0 ? { unitId, subUnitId, cellValue } : null
}

/**
 * The same writes with an even number of cells in each. For every one Univer walks the whole sheet, so many small ones
 * take long, and a big one holds the page up.
 */
function even(tasks: readonly IMutationInfo[]): IMutationInfo[] {
  const result: IMutationInfo[] = []
  let open: Write | null = null
  let cells = 0
  for (const task of tasks) {
    const write = plain(task)
    if (!write) {
      result.push(task)
      open = null
      continue
    }
    if (open?.unitId !== write.unitId || open.subUnitId !== write.subUnitId) open = null
    for (const [key, line] of Object.entries(write.cellValue)) {
      const row = Number(key)
      const width = Object.keys(line || {}).length
      if (!open || row in open.cellValue || cells + width > CELLS) {
        // A new object each time: the step itself stays as it is for the next undo.
        open = { ...write, cellValue: {} }
        cells = 0
        result.push({ id: task.id, params: open })
      }
      open.cellValue[row] = line
      cells += width
    }
  }
  return result
}

const undoParams = new WeakSet<object>()

/** Whether a mutation's params object belongs to an Undo step being replayed. */
export function isUndoMutation(params: unknown): boolean {
  return typeof params === 'object' && params !== null && undoParams.has(params)
}

/** `loaded` is false while the grid still lacks rows of the file. */
export function installUndoParts(
  runtime: UniverRuntime,
  loaded: () => boolean,
  onDone?: (item: IUndoRedoItem, undo: boolean) => void,
): IDisposable {
  const injector = runtime.univer.__getInjector()
  const commands = injector.get(ICommandService)
  const history = injector.get(IUndoRedoService)
  const books = injector.get(IUniverInstanceService)
  let step: { item: IUndoRedoItem; undo: boolean; done: boolean } | null = null
  let tasks: IMutationInfo[] = []
  /** Sheets where the person selected something after pressing undo: that stays selected. */
  let picked = new Set<string>()
  /** Undo and redo pressed since, to be done next. */
  let presses: { id: string; picked: Set<string> }[] = []
  let working = false

  const top = (undo: boolean) =>
    undo ? history.pitchTopUndoElement() : history.pitchTopRedoElement()
  const pop = (undo: boolean) => (undo ? history.popUndoToRedo() : history.popRedoToUndo())

  const end = (): void => {
    step = null
    tasks = []
    presses = []
    picked = new Set()
  }

  /** Keeps what the person selected on its cells when rows or columns come or go. */
  const follow = (task: IMutationInfo): void => {
    const change = task as IMutationInfo<IInsertRowMutationParams | IRemoveRowsMutationParams>
    const { unitId, subUnitId } = change.params
    if (!picked.has(subUnitId) || !/\.(insert|remove)-(row|col)/.test(task.id)) return
    const sheet = books.getUnit<Workbook>(unitId)?.getSheetBySheetId(subUnitId)
    if (!sheet) return
    const row = sheet.getRowCount() - 1
    const column = sheet.getColumnCount() - 1
    const moved = <T extends IRange | ISelectionCell>(range: T): T => {
      // Without its own cells it goes to those that took their place.
      const next = adjustRangeOnMutation(range, change) || range
      return {
        ...range,
        startRow: Math.min(next.startRow, row),
        endRow: Math.min(next.endRow, row),
        startColumn: Math.min(next.startColumn, column),
        endColumn: Math.min(next.endColumn, column),
      }
    }
    const service = injector.get(SheetsSelectionsService).getWorkbookSelections(unitId)
    const selections = service.getSelectionsOfWorksheet(subUnitId).map((selection) => {
      const primary = selection.primary ? moved(selection.primary) : null
      return {
        ...selection,
        range: moved(selection.range),
        primary: primary && {
          ...primary,
          actualRow: primary.startRow,
          actualColumn: primary.startColumn,
        },
      }
    })
    commands.syncExecuteCommand(SetSelectionsOperation.id, { unitId, subUnitId, selections })
  }

  const part: ICommand<{ until: number }> = {
    id: PART_COMMAND_ID,
    type: CommandType.COMMAND,
    handler: (_, params) => {
      const until = params ? params.until : 0
      let began = performance.now()
      for (let task = tasks.shift(); task; task = tasks.shift()) {
        if (task.id === SetSelectionsOperation.id) {
          const { subUnitId } = task.params as ISetSelectionsOperationParams
          // An address being typed in the name box would be replaced by what the step selects.
          if (document.activeElement instanceof HTMLInputElement) picked.add(subUnitId)
          if (picked.has(subUnitId)) continue
        }
        if (!sequenceExecute([task], commands).result) {
          // As Univer does, the step stays where it was, unless another workbook has been opened.
          if (step && top(!step.undo) === step.item) pop(!step.undo)
          end()
          return false
        }
        follow(task)
        const now = performance.now()
        if (now + now - began >= until) break
        began = now
      }
      return true
    },
  }

  const advance = (until: number): void => {
    // Presses still waiting would otherwise go to the workbook opened instead.
    if (!step || !books.getUnit(step.item.unitID)) return end()
    working = true
    try {
      const press = tasks.length > 0 ? undefined : presses.shift()
      if (press) picked = press.picked
      commands.syncExecuteCommand(press ? press.id : PART_COMMAND_ID, { until })
    } catch (err) {
      end()
      throw err
    } finally {
      working = false
    }
    if (step && !step.done && tasks.length === 0) {
      const finished = step
      finished.done = true
      if (presses.length === 0) end()
      onDone?.(finished.item, finished.undo)
      return
    }
    if (tasks.length === 0 && presses.length === 0) end()
  }

  const finish = (): void => {
    while (step) advance(Infinity)
  }

  const run = async (): Promise<void> => {
    try {
      while (step) {
        await afterTask()
        if (step) advance(performance.now() + PART_MS)
      }
    } finally {
      queriesStore.rest = null
    }
  }

  const take = (undo: boolean): boolean => {
    if (step && !working) {
      presses.push({ id: undo ? UndoCommand.id : RedoCommand.id, picked: new Set() })
      return true
    }
    const item = top(undo)
    if (!item) return false
    const list = undo ? item.undoMutations : item.redoMutations
    if (undo) {
      for (const task of list) {
        if (task.params && typeof task.params === 'object') undoParams.add(task.params)
      }
    }
    const apart = step || (undoPayloadCells(item, CELLS) > CELLS && queriesStore.idle)
    if (!apart || !loaded() || carriableSuffix([item]).length === 0) {
      if (!sequenceExecute(list, commands).result) return false
      pop(undo)
      onDone?.(item, undo)
      return true
    }
    pop(undo)
    tasks = even(list)
    const first = !step
    step = { item, undo, done: false }
    if (!first) return true
    advance(performance.now() + PART_MS)
    if (!step) return true
    queriesStore.rest = finish
    void queriesStore.write(run)
    return true
  }

  const ahead = commands.beforeCommandExecuted(
    (info: ICommandInfo, options?: IExecutionOptions) => {
      if (!step || working || info.id === UndoCommand.id || info.id === RedoCommand.id) return
      if (info.id === SetSelectionsOperation.id) {
        const { subUnitId } = info.params as ISetSelectionsOperationParams
        for (const sheets of [picked, ...presses.map((press) => press.picked)])
          sheets.add(subUnitId)
        return
      }
      // The editor opens with what the cell holds now, and the undo would go on under it.
      if (info.id === SetCellEditVisibleOperation.id)
        return (info.params as { visible: boolean }).visible ? finish() : undefined
      if (info.type !== CommandType.COMMAND) return
      if (journalSuppression.active || options?.fromFormula || VIEWING.test(info.id)) return
      finish()
    },
  )

  const handlers = [true, false].map((undo): ICommand => {
    const { id } = undo ? UndoCommand : RedoCommand
    return { id, type: CommandType.COMMAND, handler: () => take(undo) }
  })
  for (const command of handlers) {
    commands.unregisterCommand(command.id)
    commands.registerCommand(command)
  }
  const parts = commands.registerCommand(part)
  return toDisposable(() => {
    end()
    ahead.dispose()
    parts.dispose()
  })
}
