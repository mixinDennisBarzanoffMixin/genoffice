/**
 * Single-pass, style-memoized, chunked copy content builder for Sheets.
 *
 * Produces the exact HTML, Excel TSV plain text, and internal matrixFragment
 * that Univer's default clipboard hook builds, while reading each cell once,
 * caching composed CSS strings per style key, and yielding between row chunks
 * in async mode so large ranges never freeze the main thread.
 */
import {
  ObjectMatrix,
  cloneCellDataWithSpanAndDisplay,
  extractPureTextFromCell,
  generateRandomId,
  getEmptyCell,
  handleStyleToString,
  type ICellData,
  type ICellDataForSheetInterceptor,
  type ICellDataWithSpanAndDisplay,
  type IRange,
  type IStyleData,
  type Nullable,
  type Worksheet,
} from '@univerjs/core'

import { clipboardField, type ClipboardCell } from './clipboard-tsv'

export type CopyAttrs = Record<string, string>

export interface CopyHook {
  id: string
  isDefaultHook?: boolean
  onBeforeCopy?: (unitId: string, subUnitId: string, range: IRange, copyType?: string) => void
  onAfterCopy?: () => void
  onCopyCellStyle?: (row: number, col: number, rowSpan?: number, colSpan?: number) => Nullable<CopyAttrs>
  onCopyCellContent?: (row: number, col: number) => Nullable<string>
  onCopyRow?: (row: number) => Nullable<CopyAttrs>
  onCopyColumn?: (col: number) => Nullable<CopyAttrs>
  getFilteredOutRows?: (unitId: string, subUnitId: string, range: IRange) => Nullable<number[]>
  getCellValueBySpecialMatrix?: (row: number, col: number) => Nullable<ClipboardCell>
}

export interface CopyRequest {
  sheet: Worksheet
  unitId: string
  subUnitId: string
  range: IRange
  hooks: CopyHook[]
  copyType: string
}

export interface CopyContent {
  copyId: string
  plain: string
  html: string
  matrixFragment: ObjectMatrix<ICellData>
  discreteRange: { rows: number[]; cols: number[] }
}

interface CellSlot {
  row: number
  col: number
  ci: number
  rowTag: number
  relRow: number
  cell: Nullable<ICellDataForSheetInterceptor>
  merge: IRange | undefined
}

interface BuildState {
  sheet: Worksheet
  hooks: CopyHook[]
  defaultHook: CopyHook | undefined
  otherHooks: CopyHook[]
  specialHooks: CopyHook[]
  hasOtherStyle: boolean
  hasOtherContent: boolean
  hasOtherRow: boolean
  startCol: number
  cols: number[]
  merges: { topLeft: Map<string, IRange>; covered: Set<string> }
  hasMerges: boolean
  htmlSkip: Set<string>
  styleAt: (slot: CellSlot) => string
  rowTags: WeakMap<object, number>
  nextRowTag: number
  matrix: ObjectMatrix<ICellData>
}

const CHUNK_ROWS = 256
const CHUNK_MS = 16
const TABLE_OPEN =
  'xmlns="http://www.w3.org/1999/xhtml" cellspacing="0" cellpadding="0" dir="ltr" style="table-layout:fixed;font-size:10pt;font-family:Arial;width:0px;border-collapse:collapse;border:none"'

function escapeHtml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/\uFEFF/g, '').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

function formatAttrs(items: Nullable<CopyAttrs>[]): string {
  const merged: CopyAttrs = {}
  for (const item of items) {
    if (!item) continue
    for (const [key, value] of Object.entries(item)) {
      merged[key] = merged[key] ? `${merged[key]};${value}` : value
    }
  }
  return Object.entries(merged)
    .map(([key, value]) => ` ${key}="${value}"`)
    .join('')
}

function collectMerges(sheet: Worksheet, range: IRange) {
  const topLeft = new Map<string, IRange>()
  const covered = new Set<string>()
  for (const merge of sheet.getMergeData()) {
    if (
      merge.endRow < range.startRow ||
      merge.startRow > range.endRow ||
      merge.endColumn < range.startColumn ||
      merge.startColumn > range.endColumn
    ) {
      continue
    }
    topLeft.set(`${merge.startRow}:${merge.startColumn}`, merge)
    for (let r = merge.startRow; r <= merge.endRow; r += 1) {
      for (let c = merge.startColumn; c <= merge.endColumn; c += 1) {
        if (r !== merge.startRow || c !== merge.startColumn) covered.add(`${r}:${c}`)
      }
    }
  }
  return { topLeft, covered }
}

function createStyleCache(sheet: Worksheet, cols: number[]): (slot: CellSlot) => string {
  const ids = new WeakMap<object, number>()
  let nextId = 1
  const tag = (style: Nullable<IStyleData>) => {
    if (!style) return 0
    const seen = ids.get(style)
    if (seen !== undefined) return seen
    const id = nextId
    nextId += 1
    ids.set(style, id)
    return id
  }
  const colTags = cols.map((col) => tag(sheet.getColumnStyle(col)))
  const simple = new Map<string, string>()
  const composed = new Map<string, string>()
  let plainDefault: string | undefined

  return (slot: CellSlot): string => {
    const colTag = colTags[slot.ci] === undefined ? 0 : colTags[slot.ci]
    const cellStyle = slot.cell ? slot.cell.s : undefined
    const hasTheme = Boolean(slot.cell && slot.cell.themeStyle)
    const data = slot.cell ? slot.cell : null
    if (!hasTheme && slot.rowTag === 0 && colTag === 0) {
      if (!cellStyle) {
        if (plainDefault === undefined) {
          plainDefault = handleStyleToString(sheet.getComposedCellStyleByCellData(slot.row, slot.col, null))
        }
        return plainDefault
      }
      if (typeof cellStyle === 'string') {
        const hit = simple.get(cellStyle)
        if (hit !== undefined) return hit
        const css = handleStyleToString(sheet.getComposedCellStyleByCellData(slot.row, slot.col, data))
        simple.set(cellStyle, css)
        return css
      }
    }
    if (!hasTheme && (!cellStyle || typeof cellStyle === 'string')) {
      const key = `${slot.rowTag}:${colTag}:${typeof cellStyle === 'string' ? cellStyle : ''}`
      const hit = composed.get(key)
      if (hit !== undefined) return hit
      const css = handleStyleToString(sheet.getComposedCellStyleByCellData(slot.row, slot.col, data))
      composed.set(key, css)
      return css
    }
    return handleStyleToString(sheet.getComposedCellStyleByCellData(slot.row, slot.col, data))
  }
}

function defaultCellHtml(slot: CellSlot, defaultHook: CopyHook | undefined): string {
  const body = slot.cell && slot.cell.p ? slot.cell.p.body : undefined
  if (body && (body.paragraphs || body.textRuns) && defaultHook && defaultHook.onCopyCellContent) {
    const rich = defaultHook.onCopyCellContent(slot.row, slot.col)
    if (typeof rich === 'string') return rich
  }
  const content = extractPureTextFromCell(slot.cell)
  return content.trim() === '' ? content : escapeHtml(content)
}

function filteredSet(req: CopyRequest): Set<number> {
  const excluded = new Set<number>()
  for (const hook of req.hooks) {
    const rows = hook.getFilteredOutRows ? hook.getFilteredOutRows(req.unitId, req.subUnitId, req.range) : null
    if (!rows) continue
    for (const row of rows) excluded.add(row)
  }
  return excluded
}

function cellAttrs(state: BuildState, slot: CellSlot): string {
  if (slot.merge && state.defaultHook && state.defaultHook.onCopyCellStyle) {
    const rowSpan = slot.merge.endRow - slot.merge.startRow + 1
    const colSpan = slot.merge.endColumn - slot.merge.startColumn + 1
    return formatAttrs([
      state.defaultHook.onCopyCellStyle(slot.row, slot.col, rowSpan, colSpan),
      ...state.otherHooks.map((h) => (h.onCopyCellStyle ? h.onCopyCellStyle(slot.row, slot.col, rowSpan, colSpan) : null)),
    ])
  }
  const css = state.styleAt(slot)
  if (!state.hasOtherStyle) return css ? ` style="${css}"` : ''
  return formatAttrs([
    css ? { style: css } : null,
    ...state.otherHooks.map((h) => (h.onCopyCellStyle ? h.onCopyCellStyle(slot.row, slot.col) : null)),
  ])
}

function cellHtml(state: BuildState, slot: CellSlot): string {
  if (!state.hasOtherContent) return defaultCellHtml(slot, state.defaultHook)
  for (const hook of state.hooks) {
    if (!hook.onCopyCellContent) continue
    const value = hook.isDefaultHook ? defaultCellHtml(slot, state.defaultHook) : hook.onCopyCellContent(slot.row, slot.col)
    if (value) return value
  }
  return ''
}

function writeCell(state: BuildState, slot: CellSlot): string {
  const relCol = slot.col - state.startCol
  let special: Nullable<ClipboardCell> = null
  for (const hook of state.specialHooks) {
    special = hook.getCellValueBySpecialMatrix ? hook.getCellValueBySpecialMatrix(slot.row, slot.col) : null
    if (special) break
  }
  if (special) {
    const cloned = cloneCellDataWithSpanAndDisplay(special as ICellDataWithSpanAndDisplay)
    const text = clipboardField(cloned)
    if (cloned) {
      delete cloned.displayV
      state.matrix.setValue(slot.relRow, relCol, { ...getEmptyCell(), ...cloned })
    }
    return text
  }
  const raw = state.sheet.getCellRaw(slot.row, slot.col)
  if (!raw && !slot.merge) {
    state.matrix.setValue(slot.relRow, relCol, getEmptyCell())
    return ''
  }
  const base: ICellDataWithSpanAndDisplay = slot.merge
    ? {
        ...(raw ? raw : {}),
        rowSpan: slot.merge.endRow - slot.merge.startRow + 1,
        colSpan: slot.merge.endColumn - slot.merge.startColumn + 1,
      }
    : (raw as ICellDataWithSpanAndDisplay)
  const displayV = slot.cell && slot.cell.v !== null && slot.cell.v !== undefined ? String(slot.cell.v) : undefined
  const text = clipboardField(displayV !== undefined ? { ...base, displayV } : base)
  const cloned = cloneCellDataWithSpanAndDisplay(base)
  if (cloned) {
    delete cloned.displayV
    state.matrix.setValue(slot.relRow, relCol, { ...getEmptyCell(), ...cloned })
  }
  return text
}

function rowStyleTag(state: BuildState, row: number): number {
  const style = state.sheet.getRowStyle(row)
  if (!style) return 0
  const seen = state.rowTags.get(style)
  if (seen !== undefined) return seen
  const tag = state.nextRowTag
  state.nextRowTag += 1
  state.rowTags.set(style, tag)
  return tag
}

function buildRow(state: BuildState, row: number, relRow: number): { plain: string; html: string } {
  const rowTag = rowStyleTag(state, row)
  const plainCells = new Array<string>(state.cols.length)
  const tdParts: string[] = []
  for (let ci = 0; ci < state.cols.length; ci += 1) {
    const col = state.cols[ci]
    if (col === undefined) continue
    const key = state.hasMerges ? `${row}:${col}` : ''
    if (state.hasMerges && state.merges.covered.has(key)) {
      state.matrix.setValue(relRow, col - state.startCol, getEmptyCell())
      plainCells[ci] = ''
      if (!state.htmlSkip.has(key)) {
        const slot: CellSlot = { row, col, ci, rowTag, relRow, cell: state.sheet.getCell(row, col), merge: undefined }
        tdParts.push(`<td${cellAttrs(state, slot)}></td>`)
      }
      continue
    }
    const merge = state.hasMerges ? state.merges.topLeft.get(key) : undefined
    if (merge) {
      for (let mr = merge.startRow; mr <= merge.endRow; mr += 1) {
        for (let mc = merge.startColumn; mc <= merge.endColumn; mc += 1) state.htmlSkip.add(`${mr}:${mc}`)
      }
    }
    const slot: CellSlot = { row, col, ci, rowTag, relRow, cell: state.sheet.getCell(row, col), merge }
    plainCells[ci] = writeCell(state, slot)
    tdParts.push(`<td${cellAttrs(state, slot)}>${cellHtml(state, slot)}</td>`)
  }
  const trAttrs = state.hasOtherRow
    ? formatAttrs(state.hooks.map((h) => (h.onCopyRow ? h.onCopyRow(row) : null)))
    : ` style="height: ${state.sheet.getRowHeight(row)}px;"`
  return { plain: plainCells.join('\t'), html: `<tr${trAttrs}>${tdParts.join('')}</tr>` }
}

function beginCopy(req: CopyRequest) {
  for (const hook of req.hooks) hook.onBeforeCopy?.(req.unitId, req.subUnitId, req.range, req.copyType)
  const cols = Array.from({ length: req.range.endColumn - req.range.startColumn + 1 }, (_, i) => req.range.startColumn + i)
  const otherHooks = req.hooks.filter((h) => !h.isDefaultHook)
  const merges = collectMerges(req.sheet, req.range)
  const state: BuildState = {
    sheet: req.sheet,
    hooks: req.hooks,
    defaultHook: req.hooks.find((h) => h.isDefaultHook),
    otherHooks,
    specialHooks: req.hooks.filter((h) => Boolean(h.getCellValueBySpecialMatrix)),
    hasOtherStyle: otherHooks.some((h) => Boolean(h.onCopyCellStyle)),
    hasOtherContent: otherHooks.some((h) => Boolean(h.onCopyCellContent)),
    hasOtherRow: otherHooks.some((h) => Boolean(h.onCopyRow)),
    startCol: req.range.startColumn,
    cols,
    merges,
    hasMerges: merges.topLeft.size > 0 || merges.covered.size > 0,
    htmlSkip: new Set<string>(),
    styleAt: createStyleCache(req.sheet, cols),
    rowTags: new WeakMap<object, number>(),
    nextRowTag: 1,
    matrix: new ObjectMatrix<ICellData>(),
  }
  return { excluded: filteredSet(req), state }
}

function finishCopy(state: BuildState, rows: number[], plainLines: string[], htmlRows: string[]): CopyContent {
  const copyId = generateRandomId(6)
  const colGroup = `<colgroup>${state.cols
    .map((col) => `<col ${formatAttrs(state.hooks.map((h) => (h.onCopyColumn ? h.onCopyColumn(col) : null)))} />`)
    .join('')}</colgroup>`
  const html =
    state.cols.length === 0
      ? ''
      : `<google-sheets-html-origin><table data-copy-id="${copyId}" ${TABLE_OPEN}>${colGroup}\n<tbody>${htmlRows.join('')}</tbody></table>`
  return { copyId, plain: plainLines.join('\n'), html, matrixFragment: state.matrix, discreteRange: { rows, cols: state.cols } }
}

export function buildCopySync(req: CopyRequest): CopyContent {
  const { excluded, state } = beginCopy(req)
  try {
    const rows: number[] = []
    const plainLines: string[] = []
    const htmlRows: string[] = []
    for (let r = req.range.startRow; r <= req.range.endRow; r += 1) {
      if (excluded.has(r)) continue
      const built = buildRow(state, r, rows.length)
      rows.push(r)
      plainLines.push(built.plain)
      htmlRows.push(built.html)
    }
    return finishCopy(state, rows, plainLines, htmlRows)
  } finally {
    for (const hook of req.hooks) hook.onAfterCopy?.()
  }
}

export async function buildCopyAsync(req: CopyRequest, isCurrent: () => boolean): Promise<CopyContent | null> {
  const { excluded, state } = beginCopy(req)
  try {
    const rows: number[] = []
    const plainLines: string[] = []
    const htmlRows: string[] = []
    let sliceStart = performance.now()
    let sinceCheck = 0
    for (let r = req.range.startRow; r <= req.range.endRow; r += 1) {
      if (excluded.has(r)) continue
      const built = buildRow(state, r, rows.length)
      rows.push(r)
      plainLines.push(built.plain)
      htmlRows.push(built.html)
      sinceCheck += 1
      if (sinceCheck >= CHUNK_ROWS) {
        sinceCheck = 0
        if (performance.now() - sliceStart >= CHUNK_MS) {
          await new Promise<void>((resolve) => setTimeout(resolve, 0))
          if (!isCurrent()) return null
          sliceStart = performance.now()
        }
      }
    }
    return finishCopy(state, rows, plainLines, htmlRows)
  } finally {
    for (const hook of req.hooks) hook.onAfterCopy?.()
  }
}
