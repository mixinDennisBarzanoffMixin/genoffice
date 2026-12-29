/**
 * Whatever is changed while a save runs is in the file when the saving is over.
 * Edits of every kind the editor journals are made at random moments of a save,
 * through the real save flow and the real writer (sheets-main and the xlsx
 * sidecar); the file is then saved until nothing is pending, opened again and
 * compared with what the editor shows. `SEEDS=500` runs more of them, `SEED=7`
 * one of them.
 */
import { copyFile, mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { afterAll, beforeAll, expect, it, vi } from 'vitest'

import { blankXlsxBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'
import type { WorkbookFile, WorkbookSaveRequest } from '../src/shared/desktop-api'
import {
  createEditJournal,
  journalSize,
  recordCfChange,
  recordDvChange,
  recordFilterChange,
  recordHyperlinkEdit,
  recordNoteChange,
  recordPageSetup,
  recordPivotAdd,
  recordSheetRemove,
  recordBulkConstantFill,
  recordSheetProtection,
  recordSetRangeValues,
  recordSheetInsert,
  recordSheetRename,
  recordSheetTabColor,
  recordSparklineAdd,
  recordStructuralOp,
  recordTableAdd,
  recordTableEdit,
  recordVisualAdd,
  recordVisualEdit,
  removeTableAdd,
  removeVisualAdd,
  updateTableAdd,
  updateVisualAdd,
  type StructuralJournalOp,
} from '../src/renderer/edit-journal'
import { handleSave, type SaveContext } from '../src/renderer/save-actions'
import { originalFileTableName } from '../src/renderer/table-design'
import { UNPROTECTED_SHEET } from '../src/renderer/sheet-protection'
import { setToastEmitter } from '../src/renderer/toast-bus'
import { t } from '../src/renderer/i18n/locale'
import { adoptSession } from '../src/renderer/univer-sync'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

const host = vi.hoisted(() => ({ handlers: new Map<string, (...args: unknown[]) => unknown>() }))

vi.mock('electron', async () => {
  const { tmpdir } = await import('node:os')
  const contents = {
    id: 1,
    on: () => contents,
    once: () => contents,
    send: () => {},
    isDestroyed: () => false,
    setWindowOpenHandler: () => {},
    loadURL: async () => {},
    session: {},
  }
  return {
    app: {
      getPath: () => tmpdir(),
      getAppPath: () => process.cwd(),
      getLocale: () => 'en-US',
      getSystemLocale: () => 'en-US',
      getPreferredSystemLanguages: () => ['en-US'],
      isPackaged: false,
      getName: () => 'sheets',
      getVersion: () => '0',
      on: () => {},
      once: () => {},
      addRecentDocument: () => {},
      whenReady: async () => {},
    },
    ipcMain: {
      handle: (name: string, fn: (...args: unknown[]) => unknown) => host.handlers.set(name, fn),
      on: () => {},
      removeHandler: () => {},
    },
    WebContentsView: class {
      webContents = contents
    },
    BrowserWindow: class {
      static getAllWindows = () => []
      static fromWebContents = () => null
      static getFocusedWindow = () => null
    },
    dialog: {},
    shell: {},
    clipboard: {},
    nativeImage: {},
    Menu: {},
    net: {},
    protocol: {},
    screen: {},
    webContents: { getAllWebContents: () => [] },
  }
})

const PNG =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAEAAAAAoCAIAAADBrGu+AAAAWUlEQVR4nO3PUQkAIBTAwJfEnOY0kSH8OITBAtxm7fN1wwUNaEEDWtCAFjSgBQ1oQQNa0IAWNKAFDWhBA1rQgBY0oAUNaEEDWtCAFjSgBQ1oQQNa0IAWPHYBwvoQ0zwuEAYAAAAASUVORK5CYII='

type Area = { startRow: number; startColumn: number; endRow: number; endColumn: number }
type Sheet = {
  name: string
  color: string | null
  cells: Map<string, string | number>
  cf: Area[]
  dv: Area[]
  notes: Map<string, string>
  links: Map<string, string>
  setup: { frozenRows?: number; orientation?: 'portrait' | 'landscape' }
  tall: Set<number>
  filter: Area | null
  sparklines: string[]
}
type Table = { sheet: string; name: string; style: string; banded: boolean; area: Area }
type Picture = { sheet: string; row: number; column: number }

/** What the editor shows: the grid's sheets and the objects on them. */
type Screen = {
  sheets: Map<string, Sheet>
  tables: Table[]
  pictures: Map<string, Picture>
  pivots: Map<string, { sheet: string; area: Area }>
}

const blank = (name: string): Sheet => ({
  name,
  color: null,
  cells: new Map(),
  cf: [],
  dv: [],
  notes: new Map(),
  links: new Map(),
  setup: {},
  tall: new Set(),
  filter: null,
  sparklines: [],
})

let main: typeof import('../src/main/sheets-main')
let contents: Parameters<typeof import('../src/main/sheets-main').queueWorkbookForView>[0]
let dir: string

const invoke = <T>(name: string, ...args: unknown[]) =>
  Promise.resolve(host.handlers.get(name)!({ sender: contents }, ...args)) as Promise<T>

function open(path: string) {
  main.queueWorkbookForView(contents, path)
  return invoke<WorkbookFile>('workbook:select')
}

beforeAll(async () => {
  dir = await mkdtemp(join(tmpdir(), 'during-save-'))
  main = await import('../src/main/sheets-main')
  main.configureSheetsRuntime({ preloadPath: 'x', rendererUrl: 'http://x' } as never)
  contents = main.createSheetsView({ includeAiHandlers: false }).webContents
  ;(globalThis as unknown as { window: unknown }).window = { desktopApi: {} }
}, 60_000)

afterAll(() => main?.stopSheetsSidecar())

function random(seed: number) {
  let at = seed * 2654435761
  const next = (below: number) => {
    at = (at + 0x6d2b79f5) | 0
    let mix = Math.imul(at ^ (at >>> 15), 1 | at)
    mix ^= mix + Math.imul(mix ^ (mix >>> 7), 61 | mix)
    return ((mix ^ (mix >>> 14)) >>> 0) % below
  }
  return { next, pick: <T>(items: T[]) => items[next(items.length)]! }
}

/** The editor: its journal and grid, and the edits a person can make in it. */
function editor(path: string, seed: number) {
  const rng = random(seed)
  const screen: Screen = { sheets: new Map(), tables: [], pictures: new Map(), pivots: new Map() }
  const ref: { current: LazyWorkbookState | null } = { current: null }
  const log: string[] = []
  let count = 0

  const state = () => ref.current!
  const journal = () => state().editJournal
  const install = (file: WorkbookFile) => {
    ref.current = {
      editJournal: createEditJournal(),
      formulaMode: true,
      recalc: {
        timer: null,
        generation: 0,
        failed: false,
        formulaCells: new Map(),
        overlay: new Map(),
      },
      flags: { preloadComplete: true },
      mergedSheets: new Set(file.sheets.map((sheet) => sheet.id)),
      pivotDefinitions: new Map(),
      sheetProtectedRanges: new Map(),
      filterOrigins: new Map(),
      cachedFormulaValues: new Map(),
      hyperlinkTargets: new Map(),
      hiddenFileRows: new Map(),
      hiddenRowsCoveredThrough: new Map(),
      loadedRanges: new Map(),
      formulaText: new Map(),
      sheetPageBreaks: new Map(),
      restoredFilterSpans: new Map(),
      sharedFormulaGroups: new Map(),
      measuredWrapRows: new Map(),
      appliedRowKeys: new Map(),
      closure: { status: 'idle', bySheet: new Map() },
      retryTimers: new Map(),
      loadingKeys: new Map(),
      frozenStripKeys: new Map(),
      frozenRowStripKeys: new Map(),
      file,
    } as unknown as LazyWorkbookState
  }
  /** A reinstalled grid shows the file: its sheets carry the ids the file gave them. */
  const reinstall = (file: WorkbookFile) => {
    screen.sheets = new Map(
      file.sheets.map((sheet) => {
        const [old, held] = [...screen.sheets].find(([, item]) => item.name === sheet.name)!
        for (const list of [
          screen.tables,
          [...screen.pictures.values()],
          [...screen.pivots.values()],
        ]) {
          for (const item of list) if (item.sheet === old) item.sheet = sheet.id
        }
        return [sheet.id, held]
      }),
    )
    install(file)
  }

  const worksheet = (id: string) => {
    const sheet = screen.sheets.get(id)
    if (!sheet) return null
    return {
      getSheetId: () => id,
      getSheetName: () => sheet.name,
      getConditionalFormattingRules: () =>
        sheet.cf.map((area) => ({
          ranges: [area],
          rule: {
            type: 'highlightCell',
            subType: 'number',
            operator: 'greaterThan',
            value: 1,
            style: { bg: { rgb: '#ffcc00' } },
          },
        })),
      getDataValidations: () =>
        sheet.dv.map((area) => ({
          rule: { ranges: [area], type: 'whole', operator: 'greaterThan', formula1: '1' },
        })),
      getNotes: () =>
        [...sheet.notes].map(([key, note]) => {
          const [row, col] = key.split(':').map(Number)
          return { row, col, note }
        }),
      getFilter: () => {
        const area = sheet.filter
        if (!area) return null
        return {
          getRange: () => ({
            getRow: () => area.startRow,
            getColumn: () => area.startColumn,
            getHeight: () => area.endRow - area.startRow + 1,
            getWidth: () => area.endColumn - area.startColumn + 1,
          }),
          getColumnFilterCriteria: () => null,
          getFilteredOutRows: () => [],
        }
      },
    }
  }
  const workbook = {
    getId: () => 'workbook',
    isCellEditing: () => false,
    getActiveSheet: () => null,
    getDefinedNames: () => [],
    getSheets: () => [...screen.sheets.keys()].map((id) => worksheet(id)!),
    getSheetBySheetId: worksheet,
  }
  const univer = {
    univerAPI: {
      getActiveWorkbook: () => workbook,
      getFormula: () => ({ onCalculationResultApplied: () => Promise.resolve() }),
    },
    univer: {
      __getInjector: () => ({
        get: () => ({
          clearUndoRedo: () => {},
          beforeCommandExecuted: () => ({ dispose: () => {} }),
          pitchTopUndoElement: () => null,
          pitchTopRedoElement: () => null,
          _undoStacks: new Map(),
          _redoStacks: new Map(),
          getUndoRedoStacks: () => undefined,
        }),
      }),
    },
  }

  // --- the edits -----------------------------------------------------------

  const first = () => [...screen.sheets.keys()][0]!
  const sheetOf = (id: string) => screen.sheets.get(id)!
  const some = () => rng.pick([...screen.sheets.keys()])
  const column = (letter: number) => ({
    startRow: 20 + rng.next(5),
    endRow: 30,
    startColumn: letter,
    endColumn: letter,
  })
  const down = (area: Area, at: number) => ({
    ...area,
    startRow: area.startRow >= at ? area.startRow + 1 : area.startRow,
    endRow: area.endRow >= at ? area.endRow + 1 : area.endRow,
  })
  const keyed = <T>(map: Map<string, T>, at: number) =>
    new Map(
      [...map].map(([key, value]) => {
        const [row, col] = key.split(':').map(Number)
        return [`${row! >= at ? row! + 1 : row!}:${col}`, value] as const
      }),
    )
  /** The grid moves what it shows; the journal moves what it holds by itself. */
  const insert = (id: string, at: number) => {
    const sheet = sheetOf(id)
    recordStructuralOp(journal(), id, { kind: 'insert-rows', index: at, count: 1 }, sheet.name)
    sheet.cells = keyed(sheet.cells, at)
    sheet.notes = keyed(sheet.notes, at)
    // The writer leaves comments where they are: the editor sends them all again, told by the moved notes.
    if (sheet.notes.size > 0) recordNoteChange(journal(), id)
    sheet.links = keyed(sheet.links, at)
    sheet.cf = sheet.cf.map((area) => down(area, at))
    sheet.dv = sheet.dv.map((area) => down(area, at))
    if (sheet.filter) sheet.filter = down(sheet.filter, at)
    sheet.tall = new Set([...sheet.tall].map((row) => (row >= at ? row + 1 : row)))
    sheet.sparklines = sheet.sparklines.map((cell) =>
      cell.replace(/\d+$/, (row) => String(Number(row) > at ? Number(row) + 1 : Number(row))),
    )
    for (const table of screen.tables) if (table.sheet === id) table.area = down(table.area, at)
    for (const pivot of screen.pivots.values())
      if (pivot.sheet === id) pivot.area = down(pivot.area, at)
    for (const [key, picture] of screen.pictures) {
      if (picture.sheet === id && picture.row >= at)
        screen.pictures.set(key, { ...picture, row: picture.row + 1 })
    }
    // the editor moves the file's drawings it shows with the rows
    for (const visual of state().file.visuals) {
      if (visual.sheetId !== id && visual.sheetId !== journal().aliases.get(id)) continue
      if (visual.anchor.fromRow < at) continue
      visual.anchor = {
        ...visual.anchor,
        fromRow: visual.anchor.fromRow + 1,
        toRow: visual.anchor.toRow + 1,
      }
    }
  }

  /** A table as Table Design addresses it: one added this session, or one of the file. */
  const design = (
    table: Table,
    patch: { name?: string; style?: string; bandedRows?: boolean } | null,
  ) => {
    const add = journal().tableAdds.find(
      (item) => item.sheetId === table.sheet && item.name === table.name,
    )
    if (add) {
      if (patch) updateTableAdd(journal(), table.sheet, table.name, patch)
      else removeTableAdd(journal(), table.sheet, table.name)
      return
    }
    const id = journal().aliases.get(table.sheet) ?? table.sheet
    const sheet = state().file.sheets.find((item) => item.id === id)!
    // Table Design finds the file's table by where the selection is.
    const index = sheet.tables.findIndex(
      (item) => item.range.startColumn === table.area.startColumn,
    )
    const tableName = originalFileTableName(state(), id, index, sheet.tables[index]!)
    if (patch?.name) sheet.tables[index] = { ...sheet.tables[index]!, name: patch.name }
    recordTableEdit(journal(), {
      sheetId: table.sheet,
      tableName,
      ...(patch ?? { remove: true as const }),
    })
  }

  const anchor = (row: number, col: number) => ({
    fromRow: row,
    fromColumn: col,
    fromRowOffset: 0,
    fromColumnOffset: 0,
    toRow: row + 2,
    toColumn: col + 1,
    toRowOffset: 0,
    toColumnOffset: 0,
  })

  const edits: [string, () => boolean][] = [
    [
      'cell',
      () => {
        const id = some()
        const row = 40 + rng.next(8)
        const col = rng.next(3)
        const value = `v${++count}`
        recordSetRangeValues(journal(), id, { [row]: { [col]: { v: value } } })
        sheetOf(id).cells.set(`${row}:${col}`, value)
        return true
      },
    ],
    [
      'freeze',
      () => {
        const id = some()
        const frozenRows = 1 + rng.next(3)
        recordPageSetup(journal(), id, { frozenRows, frozenColumns: 0 })
        sheetOf(id).setup.frozenRows = frozenRows
        return true
      },
    ],
    [
      'orientation',
      () => {
        const id = some()
        const orientation = rng.pick(['portrait', 'landscape'] as const)
        recordPageSetup(journal(), id, { orientation })
        sheetOf(id).setup.orientation = orientation
        return true
      },
    ],
    [
      'conditional format',
      () => {
        const id = some()
        const sheet = sheetOf(id)
        if (sheet.cf.length > 1) sheet.cf.shift()
        else sheet.cf.push(column(5 + rng.next(3)))
        recordCfChange(journal(), id)
        return true
      },
    ],
    [
      'data validation',
      () => {
        const id = some()
        const sheet = sheetOf(id)
        if (sheet.dv.length > 1) sheet.dv.shift()
        else sheet.dv.push(column(9 + rng.next(3)))
        recordDvChange(journal(), id)
        return true
      },
    ],
    [
      'note',
      () => {
        const id = some()
        const key = `${40 + rng.next(3)}:${4 + rng.next(2)}`
        sheetOf(id).notes.set(key, `n${++count}`)
        recordNoteChange(journal(), id)
        return true
      },
    ],
    [
      'link',
      () => {
        const id = some()
        const row = 40 + rng.next(3)
        const target = `https://example.com/${++count}`
        recordHyperlinkEdit(journal(), id, row, 6, target)
        sheetOf(id).links.set(`${row}:6`, target)
        return true
      },
    ],
    [
      'filter',
      () => {
        const id = first()
        const sheet = sheetOf(id)
        sheet.filter = { startRow: 50, endRow: 52 + rng.next(4), startColumn: 0, endColumn: 1 }
        recordFilterChange(journal(), id)
        return true
      },
    ],
    [
      'tab colour',
      () => {
        const id = some()
        const color = rng.pick(['#FF0000', '#00B050', '#0070C0'])
        const file = state().file.sheets.find(
          (sheet) => sheet.id === (journal().aliases.get(id) ?? id),
        )
        recordSheetTabColor(journal(), id, color, file?.tabColor ?? null)
        sheetOf(id).color = color
        return true
      },
    ],
    [
      'rename sheet',
      () => {
        const id = [...screen.sheets.keys()][1]!
        const name = `Tab ${++count}`
        const file = state().file.sheets.find(
          (sheet) => sheet.id === (journal().aliases.get(id) ?? id),
        )
        recordSheetRename(journal(), id, name, file?.name ?? sheetOf(id).name)
        sheetOf(id).name = name
        return true
      },
    ],
    [
      'add sheet',
      () => {
        if (screen.sheets.size > 3) return false
        const id = `grid-${++count}`
        recordSheetInsert(journal(), id, `New ${count}`)
        screen.sheets.set(id, blank(`New ${count}`))
        return true
      },
    ],
    [
      'row height',
      () => {
        const id = some()
        const row = 35 + rng.next(4)
        const op: StructuralJournalOp = { kind: 'set-row-size', start: row, end: row, size: 33 }
        recordStructuralOp(journal(), id, op)
        sheetOf(id).tall.add(row)
        return true
      },
    ],
    [
      'insert row',
      () => {
        // The writer refuses, and says so, rows moving under a pivot table's source.
        if (screen.pivots.size > 0) return false
        // Nor does it move a sparkline with its row, during a save or not.
        if (sheetOf(first()).sparklines.length > 0) return false
        insert(first(), 0)
        return true
      },
    ],
    [
      'add table',
      () => {
        if (screen.tables.length > 2) return false
        const id = first()
        const col = 14 + 3 * rng.next(4)
        if (screen.tables.some((table) => table.area.startColumn === col)) return false
        const name = `Added${++count}`
        const area = { startRow: 60, endRow: 62, startColumn: col, endColumn: col + 1 }
        recordTableAdd(journal(), {
          sheetId: id,
          area,
          name,
          columnNames: ['a', 'b'],
          bandedRows: true,
        })
        screen.tables.push({ sheet: id, name, style: 'TableStyleMedium2', banded: true, area })
        return true
      },
    ],
    [
      'restyle table',
      () => {
        if (screen.tables.length === 0) return false
        const table = rng.pick(screen.tables)
        table.style = rng.pick(['TableStyleLight1', 'TableStyleMedium4', 'TableStyleDark2'])
        design(table, { style: table.style })
        return true
      },
    ],
    [
      'band table',
      () => {
        if (screen.tables.length === 0) return false
        const table = rng.pick(screen.tables)
        table.banded = !table.banded
        design(table, { bandedRows: table.banded })
        return true
      },
    ],
    [
      'rename table',
      () => {
        if (screen.tables.length === 0) return false
        const table = rng.pick(screen.tables)
        const name = `Named${++count}`
        design(table, { name })
        table.name = name
        return true
      },
    ],
    [
      'remove table',
      () => {
        if (screen.tables.length < 2) return false
        const table = rng.pick(screen.tables)
        design(table, null)
        screen.tables.splice(screen.tables.indexOf(table), 1)
        return true
      },
    ],
    [
      'add picture',
      () => {
        if (screen.pictures.size > 3) return false
        const id = `picture-${++count}`
        const sheet = first()
        const at = { row: 5 + rng.next(5), column: 14 + rng.next(6) }
        recordVisualAdd(journal(), {
          id,
          sheetId: sheet,
          kind: 'image',
          anchor: anchor(at.row, at.column),
          mediaType: 'image/png',
          mediaDataUrl: PNG,
        })
        screen.pictures.set(id, { sheet, ...at })
        return true
      },
    ],
    [
      'move picture',
      () => {
        if (screen.pictures.size === 0) return false
        const [id, picture] = rng.pick([...screen.pictures])
        const next = { sheet: picture.sheet, row: 5 + rng.next(8), column: 14 + rng.next(8) }
        const to = anchor(next.row, next.column)
        if (!updateVisualAdd(journal(), id, { anchor: to })) {
          const file = state().file.visuals.find(
            (visual) =>
              picture.row === visual.anchor.fromRow && picture.column === visual.anchor.fromColumn,
          )
          if (!file || !recordVisualEdit(journal(), file, { anchor: to }))
            throw new Error(`lost ${id}`)
          file.anchor = to
        } else {
          for (const visual of journal().visualAdds) if (visual.id === id) visual.anchor = to
        }
        screen.pictures.set(id, next)
        return true
      },
    ],
    [
      'delete picture',
      () => {
        if (screen.pictures.size < 2) return false
        const [id, picture] = rng.pick([...screen.pictures])
        if (!removeVisualAdd(journal(), id)) {
          const file = state().file.visuals.find(
            (visual) =>
              picture.row === visual.anchor.fromRow && picture.column === visual.anchor.fromColumn,
          )
          if (!file || !recordVisualEdit(journal(), file, { remove: true }))
            throw new Error(`lost ${id}`)
          state().file.visuals = state().file.visuals.filter((visual) => visual !== file)
        }
        screen.pictures.delete(id)
        return true
      },
    ],
    [
      'pivot table',
      () => {
        if (screen.pivots.size > 0) return false
        const id = first()
        const area = { startRow: 70, endRow: 73, startColumn: 0, endColumn: 1 }
        const name = `Pivot${++count}`
        const header = [...sheetOf(id).cells].find(([, value]) => value === 'Region')![0]
        const row = Number(header.split(':')[0])
        recordPivotAdd(journal(), {
          sheetId: id,
          sourceSheetId: id,
          sourceArea: { startRow: row, endRow: row + 3, startColumn: 0, endColumn: 1 },
          location: area,
          name,
          fieldNames: ['Region', 'Amount'],
          rowFieldIndices: [0],
          rowItems: ['East', 'West', 'North'],
          values: [{ fieldIndex: 1, agg: 'sum' }],
        })
        screen.pivots.set(name, { sheet: id, area: { ...area } })
        return true
      },
    ],
    [
      'move pivot table',
      () => {
        for (const [name, pivot] of screen.pivots) {
          // As the Fields pane changes a pivot table added this session: in place.
          const add = journal().pivotAdds.find((item) => item.name === name)
          if (!add || add.values.length > 1) return false
          pivot.area = { ...pivot.area, endColumn: 2 }
          Object.assign(add, {
            values: [...add.values, { fieldIndex: 1, agg: 'count' }],
            location: { ...add.location, endColumn: 2 },
          })
          return true
        }
        return false
      },
    ],
    [
      'sparkline',
      () => {
        const id = first()
        const row = 80 + ++count
        recordSparklineAdd(journal(), {
          id: `spark-${count}`,
          sheetId: id,
          type: 'line',
          cells: [{ cell: `C${row}`, sourceRef: `${sheetOf(id).name}!A1:B1` }],
        })
        sheetOf(id).sparklines.push(`C${row}`)
        return true
      },
    ],
  ]

  const act = (times: number) => {
    for (let done = 0; done < times;) {
      const [name, edit] = rng.pick(edits)
      if (!edit()) continue
      log.push(name)
      done += 1
    }
  }

  return {
    rng,
    screen,
    ref,
    log,
    act,
    install,
    reinstall,
    univer,
    sheet: blank,
    path,
    journal,
    state,
    design,
    anchor,
  }
}

type Editor = ReturnType<typeof editor>

/** The save flow as the app wires it, on the real writer; `during` runs at every moment it yields. */
function context(app: Editor, during: (moment: string) => void): SaveContext {
  const desktop = (globalThis as unknown as { window: { desktopApi: Record<string, unknown> } })
    .window.desktopApi
  Object.assign(desktop, {
    saveWorkbookEdits: async (request: WorkbookSaveRequest) => {
      during('sent')
      const result = await invoke('workbook:save', structuredClone(request))
      during('written')
      return result
    },
    closeWorkbook: (id: string) => invoke('workbook:close', id),
  })
  return {
    univerRef: { current: app.univer },
    lazyWorkbookRef: app.ref,
    setMessage: () => {},
    openLazyWorkbook: async (file: WorkbookFile) => {
      // As the app does: the session before goes, unless it is the one being opened.
      const previous = app.state().file.sessionId
      if (previous !== file.sessionId) await invoke('workbook:close', previous)
      app.reinstall(file)
      return true
    },
    adoptSavedSession: (
      file: WorkbookFile,
      reshaped?: ReadonlyMap<string, readonly StructuralJournalOp[]>,
    ) => {
      const before = app.state().file.sessionId
      adoptSession(app.state(), file, reshaped)
      void invoke('workbook:close', before)
    },
    stashViewRestore: () => {},
  } as unknown as SaveContext
}

/** A workbook with two sheets, a table and a picture, written by the writer under test. */
async function fixture(): Promise<string> {
  const path = join(dir, 'fixture.xlsx')
  await writeFile(path, await blankXlsxBuffer())
  const app = editor(path, 1)
  const file = await open(path)
  const id = file.sheets[0]!.id
  app.screen.sheets = new Map(file.sheets.map((sheet) => [sheet.id, blank(sheet.name)]))
  app.install(file)
  recordSheetInsert(app.journal(), 'grid-2', 'Second')
  app.screen.sheets.set('grid-2', blank('Second'))
  const values = [
    ['Region', 'Amount'],
    ['East', 10],
    ['West', 20],
    ['North', 40],
  ]
  recordSetRangeValues(
    app.journal(),
    id,
    Object.fromEntries(
      values.map((row, at) => [at, Object.fromEntries(row.map((v, col) => [col, { v }]))]),
    ),
  )
  recordTableAdd(app.journal(), {
    sheetId: id,
    area: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 },
    name: 'Sales',
    columnNames: ['Region', 'Amount'],
    bandedRows: true,
  })
  recordVisualAdd(app.journal(), {
    id: 'seed',
    sheetId: id,
    kind: 'image',
    anchor: {
      fromRow: 2,
      fromColumn: 14,
      fromRowOffset: 0,
      fromColumnOffset: 0,
      toRow: 4,
      toColumn: 15,
      toRowOffset: 0,
      toColumnOffset: 0,
    },
    mediaType: 'image/png',
    mediaDataUrl: PNG,
  })
  const saved = await handleSave(
    context(app, () => {}),
    'save',
    true,
  )
  expect(saved.ok, JSON.stringify(saved)).toBe(true)
  return path
}

function loaded(app: Editor, file: WorkbookFile) {
  app.screen.sheets = new Map(file.sheets.map((sheet) => [sheet.id, blank(sheet.name)]))
  app.install(file)
  const id = file.sheets[0]!.id
  const sheet = app.screen.sheets.get(id)!
  const values = [
    ['Region', 'Amount'],
    ['East', 10],
    ['West', 20],
    ['North', 40],
  ]
  for (const [row, line] of values.entries()) {
    for (const [col, value] of line.entries()) sheet.cells.set(`${row}:${col}`, value)
  }
  app.screen.tables = [
    {
      sheet: id,
      name: 'Sales',
      style: 'TableStyleMedium2',
      banded: true,
      area: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 },
    },
  ]
  app.screen.pictures = new Map([['seed', { sheet: id, row: 2, column: 14 }]])
}

const address = (key: string) => {
  const [row, col] = key.split(':').map(Number)
  return `${String.fromCharCode(65 + col!)}${row! + 1}`
}
const range = ({ startRow, startColumn, endRow, endColumn }: Area) => {
  const at = address(`${startRow}:${startColumn}`)
  const to = address(`${endRow}:${endColumn}`)
  return at === to ? at : `${at}:${to}`
}

/** The same questions asked of the editor and of the file it wrote. */
async function shown(path: string, app: Editor) {
  const names = [...app.screen.sheets.values()].map((sheet) => sheet.name)
  const file = await open(path)
  const zip = await JSZip.loadAsync(await readFile(path))
  const text = async (name: string) => (await zip.file(name)?.async('string')) ?? ''
  const relation = async (part: string) => {
    const at = part.lastIndexOf('/')
    const rels = await text(`${part.slice(0, at)}/_rels${part.slice(at)}.rels`)
    return [...rels.matchAll(/<Relationship\b[^>]*>/g)].map(([tag]) => ({
      id: /Id="([^"]+)"/.exec(tag)![1]!,
      type: /Type="[^"]*\/([^"/]+)"/.exec(tag)![1]!,
      target: /Target="([^"]+)"/.exec(tag)![1]!,
    }))
  }
  const part = (target: string) =>
    target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\.\//, '')}`
  const book = await text('xl/workbook.xml')
  const parts = await relation('xl/workbook.xml')
  const strings = [...(await text('xl/sharedStrings.xml')).matchAll(/<si>([\s\S]*?)<\/si>/g)].map(
    ([, item]) => [...item!.matchAll(/<t[^>]*>([^<]*)<\/t>/g)].map((match) => match[1]).join(''),
  )
  const found: Record<string, unknown> = {}
  const listed = [...book.matchAll(/<sheet\b[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"/g)]
  for (const [, name, rid] of listed) {
    const target = part(parts.find((item) => item.id === rid)!.target)
    const xml = await text(target)
    const own = await relation(target)
    const cells = new Map<string, string>()
    for (const [, at, attrs, body] of xml.matchAll(
      /<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g,
    )) {
      const inline = /<t[^>]*>([^<]*)<\/t>/.exec(body ?? '')?.[1]
      const value = /<v>([^<]*)<\/v>/.exec(body ?? '')?.[1]
      const held = inline ?? (attrs!.includes('t="s"') ? strings[Number(value)] : value)
      if (held !== undefined) cells.set(at!, held)
    }
    const comments = own.find((item) => item.type === 'comments')
    const notes = comments
      ? [
          ...(await text(part(comments.target))).matchAll(
            /<comment ref="([A-Z]+\d+)"[\s\S]*?<\/comment>/g,
          ),
        ].map(
          (match) =>
            `${match[1]} ${[...match[0].matchAll(/<t[^>]*>([^<]*)<\/t>/g)].map((t) => t[1]).join('')}`,
        )
      : []
    const links = [...xml.matchAll(/<hyperlink ref="([A-Z]+\d+)"[^>]*r:id="([^"]+)"/g)].map(
      (match) => `${match[1]} ${own.find((item) => item.id === match[2])!.target}`,
    )
    const tables = []
    for (const item of own.filter((entry) => entry.type === 'table')) {
      const table = await text(part(item.target))
      tables.push(
        [
          /<table [^>]*\bname="([^"]+)"/.exec(table)![1],
          /<table [^>]*\bref="([^"]+)"/.exec(table)![1],
          /<tableStyleInfo [^>]*\bname="([^"]+)"/.exec(table)?.[1],
          /showRowStripes="1"/.test(table) ? 'banded' : 'plain',
        ].join(' '),
      )
    }
    const sheet = file.sheets.find((item) => item.name === name)!
    found[name!] = {
      color: sheet.tabColor?.toUpperCase() ?? null,
      cells: [...cells].sort(),
      cf: [...xml.matchAll(/<conditionalFormatting sqref="([^"]+)"/g)]
        .map((match) => match[1])
        .sort(),
      dv: [...xml.matchAll(/<dataValidation\b[^>]*sqref="([^"]+)"/g)]
        .map((match) => match[1])
        .sort(),
      notes: notes.sort(),
      links: links.sort(),
      frozen: Number(/<pane [^>]*\bySplit="(\d+)"/.exec(xml)?.[1] ?? 0),
      orientation: /<pageSetup [^>]*orientation="([a-z]+)"/.exec(xml)?.[1] ?? null,
      tall: [...xml.matchAll(/<row r="(\d+)"[^>]*ht="33"/g)]
        .map((match) => Number(match[1]) - 1)
        .sort((a, b) => a - b),
      filter: /<autoFilter ref="([^"]+)"/.exec(xml)?.[1] ?? null,
      sparklines: [...xml.matchAll(/<xm:sqref>([^<]+)<\/xm:sqref>/g)]
        .map((match) => match[1])
        .sort(),
      tables: tables.sort(),
      pictures: file.visuals
        .filter((visual) => visual.sheetId === sheet.id)
        .map((visual) => `${visual.anchor.fromRow}:${visual.anchor.fromColumn}`)
        .sort(),
      pivots: sheet.pivotTables.map((pivot) => pivot.outputRef).sort(),
    }
  }
  await invoke('workbook:close', file.sessionId)
  expect(
    listed.map((match) => match[1]),
    'the sheets',
  ).toEqual(names)
  return found
}

function expected(app: Editor) {
  return Object.fromEntries(
    [...app.screen.sheets].map(([id, sheet]) => [
      sheet.name,
      {
        color: sheet.color,
        cells: [...sheet.cells].map(([key, value]) => [address(key), String(value)]).sort(),
        cf: sheet.cf.map(range).sort(),
        dv: sheet.dv.map(range).sort(),
        notes: [...sheet.notes].map(([key, note]) => `${address(key)} ${note}`).sort(),
        links: [...sheet.links].map(([key, target]) => `${address(key)} ${target}`).sort(),
        frozen: sheet.setup.frozenRows ?? 0,
        orientation: sheet.setup.orientation ?? null,
        tall: [...sheet.tall].sort((a, b) => a - b),
        filter: sheet.filter ? range(sheet.filter) : null,
        sparklines: [...sheet.sparklines].sort(),
        tables: app.screen.tables
          .filter((table) => table.sheet === id)
          .map((table) =>
            [table.name, range(table.area), table.style, table.banded ? 'banded' : 'plain'].join(
              ' ',
            ),
          )
          .sort(),
        pictures: [...app.screen.pictures.values()]
          .filter((picture) => picture.sheet === id)
          .map((picture) => `${picture.row}:${picture.column}`)
          .sort(),
        pivots: [...app.screen.pivots.values()]
          .filter((pivot) => pivot.sheet === id)
          .map((pivot) => range(pivot.area)),
      },
    ]),
  )
}

/** One session: edits, a save with more edits at random moments of it, then saving until done. */
async function run(source: string, seed: number) {
  const path = join(dir, `seed-${seed}.xlsx`)
  await copyFile(source, path)
  const app = editor(path, seed)
  loaded(app, await open(path))
  let budget = 0
  const moments: string[] = []
  const ctx = context(app, (moment) => {
    if (budget === 0 || app.rng.next(3) === 0) return
    const times = 1 + app.rng.next(Math.min(3, budget))
    budget -= times
    const from = app.log.length
    app.act(times)
    moments.push(`${moment}: ${app.log.slice(from).join(', ')}`)
  })
  for (let round = 0; round < 3; round += 1) {
    const from = app.log.length
    app.act(1 + app.rng.next(3))
    moments.push(`before: ${app.log.slice(from).join(', ')}`)
    budget = 1 + app.rng.next(5)
    const idle = journalSize(app.journal()) === 0
    const outcome = await handleSave(ctx, 'save', true)
    budget = 0
    const story = `seed ${seed}\n${moments.join('\n')}`
    expect(
      outcome.ok || (outcome.reason === 'no-edits' && idle),
      `${story}\n${JSON.stringify(outcome)}`,
    ).toBe(true)
    // The next save: what the last one left pending, as pressing Save again would.
    for (let again = 0; journalSize(app.journal()) > 0 && again < 4; again += 1) {
      const next = await handleSave(ctx, 'save', true)
      expect(next.ok, `${story}\n${JSON.stringify(next)}`).toBe(true)
    }
    expect(journalSize(app.journal()), `${story}\nnothing stays pending`).toBe(0)
  }
  const wanted = expected(app)
  await invoke('workbook:close', app.state().file.sessionId)
  const got = await shown(path, app)
  if (process.env.SEED && JSON.stringify(got) !== JSON.stringify(wanted))
    console.log(JSON.stringify({ got, wanted }))
  expect(got, `seed ${seed}\n${moments.join('\n')}`).toEqual(wanted)
}

const seeds = process.env.SEED
  ? [Number(process.env.SEED)]
  : Array.from({ length: Number(process.env.SEEDS ?? 40) }, (_, at) => at + 1)

it(
  'writes every change made while a save runs',
  async () => {
    const source = await fixture()
    const failed: string[] = []
    for (const seed of seeds) {
      await run(source, seed).catch((error: unknown) => {
        failed.push(
          `seed ${seed}: ${error instanceof Error ? error.message.slice(0, 1500) : String(error)}`,
        )
      })
    }
    expect(
      failed.length,
      `${failed.length} of ${seeds.length} seeds\n${failed.slice(0, 5).join('\n\n')}`,
    ).toBe(0)
  },
  30_000 + seeds.length * 3_000,
)

/** Makes `before`, saves it, and makes `during` while that save's write is out. */
async function once(name: string, before: (app: Editor) => void, during: (app: Editor) => void) {
  const path = join(dir, `${name}.xlsx`)
  await copyFile(await fixture(), path)
  const app = editor(path, 1)
  loaded(app, await open(path))
  before(app)
  let done = false
  const toasts: string[] = []
  setToastEmitter((toast) => toasts.push(toast.text))
  const ctx = context(app, (moment) => {
    if (done || moment !== 'sent') return
    done = true
    during(app)
  })
  const outcomes = [await handleSave(ctx, 'save', true)]
  for (let again = 0; journalSize(app.journal()) > 0 && again < 4; again += 1) {
    outcomes.push(await handleSave(ctx, 'save', true))
  }
  expect(outcomes.map((outcome) => outcome.ok)).toEqual(outcomes.map(() => true))
  expect(journalSize(app.journal()), 'nothing stays pending').toBe(0)
  await invoke('workbook:close', app.state().file.sessionId)
  const file = await open(path)
  await invoke('workbook:close', file.sessionId)
  setToastEmitter(null)
  return {
    toasts,
    sheets: file.sheets,
    pictures: file.visuals
      .slice()
      .sort((a, b) => a.drawingIndex! - b.drawingIndex!)
      .map((visual) => `${visual.anchor.fromRow}:${visual.anchor.fromColumn}`),
  }
}

const picture = (app: Editor, id: string, row: number, column: number) =>
  recordVisualAdd(app.journal(), {
    id,
    sheetId: app.state().file.sheets[0]!.id,
    kind: 'image',
    anchor: app.anchor(row, column),
    mediaType: 'image/png',
    mediaDataUrl: PNG,
  })

const drop = (app: Editor) => {
  const visual = app.state().file.visuals[0]!
  expect(recordVisualEdit(app.journal(), visual, { remove: true })).toBe(true)
  app.state().file.visuals = app.state().file.visuals.filter((item) => item !== visual)
}

it('moves the picture that was moved after a deletion the write holds', async () => {
  const got = await once(
    'after-delete',
    (app) => {
      picture(app, 'second', 10, 14)
      picture(app, 'third', 14, 14)
    },
    () => {},
  )
  expect(got.pictures).toEqual(['2:14', '10:14', '14:14'])
  expect(got.toasts).not.toContain(t('appUndoneKept'))
  const path = join(dir, 'after-delete.xlsx')
  const app = editor(path, 1)
  loaded(app, await open(path))
  drop(app)
  let done = false
  const ctx = context(app, (moment) => {
    if (done || moment !== 'sent') return
    done = true
    const visual = app.state().file.visuals[0]!
    expect(recordVisualEdit(app.journal(), visual, { anchor: app.anchor(20, 16) })).toBe(true)
  })
  expect((await handleSave(ctx, 'save', true)).ok).toBe(true)
  while (journalSize(app.journal()) > 0) expect((await handleSave(ctx, 'save', true)).ok).toBe(true)
  await invoke('workbook:close', app.state().file.sessionId)
  const file = await open(path)
  await invoke('workbook:close', file.sessionId)
  expect(file.visuals.map((visual) => visual.anchor.fromRow).sort((a, b) => a - b)).toEqual([
    14, 20,
  ])
}, 60_000)

it('takes rows of a sheet added during the save of a new picture', async () => {
  const got = await once(
    'late-sheet',
    (app) => picture(app, 'new', 10, 14),
    (app) => {
      recordSheetInsert(app.journal(), 'grid-3', 'Third')
      app.screen.sheets.set('grid-3', blank('Third'))
      recordStructuralOp(app.journal(), 'grid-3', {
        kind: 'set-row-size',
        start: 1,
        end: 1,
        size: 33,
      })
    },
  )
  expect(got.sheets.map((sheet) => sheet.name)).toContain('Third')
  expect(got.pictures).toEqual(['2:14', '10:14'])
  expect(got.toasts).not.toContain(t('appUndoneKept'))
}, 60_000)

it('keeps the order two new pictures are put in during their save', async () => {
  const got = await once(
    'order',
    (app) => {
      picture(app, 'low', 10, 14)
      picture(app, 'high', 14, 14)
    },
    (app) => app.journal().visualAdds.reverse(),
  )
  expect(got.pictures).toEqual(['2:14', '14:14', '10:14'])
  expect(got.toasts).not.toContain(t('appUndoneKept'))
}, 60_000)

it('restyles the right table after chained renames', async () => {
  const table = (app: Editor, name: string, column: number) => ({
    sheet: app.state().file.sheets[0]!.id,
    name,
    style: '',
    banded: true,
    area: { startRow: 0, endRow: 3, startColumn: column, endColumn: column + 1 },
  })
  const path = join(dir, 'chain.xlsx')
  await copyFile(await fixture(), path)
  const app = editor(path, 1)
  loaded(app, await open(path))
  const id = app.state().file.sheets[0]!.id
  recordTableAdd(app.journal(), {
    sheetId: id,
    area: { startRow: 60, endRow: 62, startColumn: 4, endColumn: 5 },
    name: 'Bee',
    columnNames: ['a', 'b'],
    bandedRows: true,
  })
  let late = false
  const ctx = context(app, (moment) => {
    if (!late || moment !== 'sent') return
    late = false
    app.design(table(app, 'Bee', 0), { style: 'TableStyleDark2' })
  })
  expect((await handleSave(ctx, 'save', true)).ok).toBe(true)
  app.design(table(app, 'Bee', 4), { name: 'Sea' })
  app.design(table(app, 'Sales', 0), { name: 'Bee' })
  late = true
  expect((await handleSave(ctx, 'save', true)).ok).toBe(true)
  while (journalSize(app.journal()) > 0) expect((await handleSave(ctx, 'save', true)).ok).toBe(true)
  await invoke('workbook:close', app.state().file.sessionId)
  const found = Object.values((await shown(path, app)) as Record<string, { tables: string[] }>)[0]!
  expect(found.tables).toEqual([
    'Bee A1:B4 TableStyleDark2 banded',
    'Sea E61:F63 TableStyleMedium2 banded',
  ])
}, 60_000)

it('says what the file keeps of a deletion undone during its save', async () => {
  const got = await once('undone', drop, (app) => app.journal().visualEdits.clear())
  expect(got.pictures).toEqual([])
  expect(got.toasts).toContain(t('appUndoneKept'))
}, 60_000)

it('says the file keeps a filter and a protection taken off during their save', async () => {
  const id = (app: Editor) => app.state().file.sheets[0]!.id
  const got = await once(
    'taken-off',
    (app) => {
      app.screen.sheets.get(id(app))!.filter = {
        startRow: 0,
        endRow: 3,
        startColumn: 0,
        endColumn: 1,
      }
      recordFilterChange(app.journal(), id(app))
      recordSheetProtection(
        app.journal(),
        id(app),
        { ...UNPROTECTED_SHEET, protected: true },
        undefined,
      )
    },
    (app) => {
      app.screen.sheets.get(id(app))!.filter = null
      recordFilterChange(app.journal(), id(app))
      recordSheetProtection(app.journal(), id(app), UNPROTECTED_SHEET, undefined)
    },
  )
  expect(got.toasts).toContain(t('appUndoneKept'))
}, 60_000)

/** A second sheet that lives only in this session, gone again before the file ever has it. */
const passing = (app: Editor) => {
  recordSheetInsert(app.journal(), 'grid-9', 'Passing')
  app.screen.sheets.set('grid-9', blank('Passing'))
  recordVisualAdd(app.journal(), {
    id: 'passing',
    sheetId: 'grid-9',
    kind: 'image',
    anchor: app.anchor(1, 1),
    mediaType: 'image/png',
    mediaDataUrl: PNG,
  })
  recordSheetRemove(app.journal(), 'grid-9')
  app.screen.sheets.delete('grid-9')
}

it('saves after a sheet with a new picture was removed again', async () => {
  const got = await once(
    'passing',
    (app) => {
      passing(app)
      app.journal().pageSetup.set(app.state().file.sheets[0]!.id, { orientation: 'landscape' })
    },
    () => {},
  )
  expect(got.pictures).toEqual(['2:14'])
}, 60_000)

it('says nothing about what left with a sheet removed during the save', async () => {
  const got = await once(
    'removed-sheet',
    (app) => {
      recordSheetInsert(app.journal(), 'grid-3', 'Third')
      app.screen.sheets.set('grid-3', blank('Third'))
      app.journal().pageSetup.set('grid-3', { orientation: 'landscape' })
      picture(app, 'new', 10, 14)
    },
    (app) => {
      recordSheetRemove(app.journal(), 'grid-3')
      app.screen.sheets.delete('grid-3')
    },
  )
  expect(got.sheets.map((sheet) => sheet.name)).not.toContain('Third')
  expect(got.toasts).not.toContain(t('appUndoneKept'))
}, 60_000)

it('says the file keeps a fill undone during its save', async () => {
  const got = await once(
    'fill',
    (app) => {
      recordBulkConstantFill(app.journal(), {
        sheetId: app.state().file.sheets[0]!.id,
        startRow: 10,
        endRow: 12,
        startColumn: 0,
        endColumn: 0,
        value: 'x',
      })
    },
    (app) => app.journal().bulkConstantFills.clear(),
  )
  expect(got.toasts).toContain(t('appUndoneKept'))
}, 60_000)
