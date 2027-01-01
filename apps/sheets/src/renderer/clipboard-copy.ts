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

export interface CopyContent {
  copyId: string
  plain: string
  html: string
  matrixFragment: ObjectMatrix<ICellData>
  discreteRange: { rows: number[]; cols: number[] }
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

function createStyleCache(sheet: Worksheet, cols: number[]) {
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

  return (
    row: number,
    col: number,
    ci: number,
    rowTag: number,
    cell: Nullable<ICellDataForSheetInterceptor>,
  ): string => {
    const colTag = colTags[ci] === undefined ? 0 : colTags[ci]
    const cellStyle = cell ? cell.s : undefined
    const hasTheme = Boolean(cell && cell.themeStyle)
    if (!hasTheme && rowTag === 0 && colTag === 0) {
      if (!cellStyle) {
        if (plainDefault === undefined) {
          plainDefault = handleStyleToString(sheet.getComposedCellStyleByCellData(row, col, null))
        }
        return plainDefault
      }
      if (typeof cellStyle === 'string') {
        const hit = simple.get(cellStyle)
        if (hit !== undefined) return hit
        const css = handleStyleToString(sheet.getComposedCellStyleByCellData(row, col, cell ? cell : null))
        simple.set(cellStyle, css)
        return css
      }
    }
    if (!hasTheme && (!cellStyle || typeof cellStyle === 'string')) {
      const key = `${rowTag}:${colTag}:${typeof cellStyle === 'string' ? cellStyle : ''}`
      const hit = composed.get(key)
      if (hit !== undefined) return hit
      const css = handleStyleToString(sheet.getComposedCellStyleByCellData(row, col, cell ? cell : null))
      composed.set(key, css)
      return css
    }
    return handleStyleToString(sheet.getComposedCellStyleByCellData(row, col, cell ? cell : null))
  }
}

function defaultCellHtml(
  cell: Nullable<ICellDataForSheetInterceptor>,
  row: number,
  col: number,
  defaultHook: CopyHook | undefined,
): string {
  const body = cell && cell.p ? cell.p.body : undefined
  if (body && (body.paragraphs || body.textRuns) && defaultHook && defaultHook.onCopyCellContent) {
    const rich = defaultHook.onCopyCellContent(row, col)
    if (typeof rich === 'string') return rich
  }
  const content = extractPureTextFromCell(cell)
  return content.trim() === '' ? content : escapeHtml(content)
}

function filteredSet(hooks: CopyHook[], unitId: string, subUnitId: string, range: IRange): Set<number> {
  const excluded = new Set<number>()
  for (const hook of hooks) {
    const rows = hook.getFilteredOutRows ? hook.getFilteredOutRows(unitId, subUnitId, range) : null
    if (!rows) continue
    for (const row of rows) excluded.add(row)
  }
  return excluded
}

function nextMacrotask(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0))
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
  cols: number[]
  merges: { topLeft: Map<string, IRange>; covered: Set<string> }
  hasMerges: boolean
  htmlSkip: Set<string>
  styleAt: ReturnType<typeof createStyleCache>
  rowTags: WeakMap<object, number>
  nextRowTag: number
  matrix: ObjectMatrix<ICellData>
}

function cellAttrs(
  state: BuildState,
  row: number,
  col: number,
  ci: number,
  rowTag: number,
  cell: Nullable<ICellDataForSheetInterceptor>,
  merge: IRange | undefined,
): string {
  if (merge && state.defaultHook && state.defaultHook.onCopyCellStyle) {
    const rowSpan = merge.endRow - merge.startRow + 1
    const colSpan = merge.endColumn - merge.startColumn + 1
    return formatAttrs([
      state.defaultHook.onCopyCellStyle(row, col, rowSpan, colSpan),
      ...state.otherHooks.map((h) => (h.onCopyCellStyle ? h.onCopyCellStyle(row, col, rowSpan, colSpan) : null)),
    ])
  }
  const css = state.styleAt(row, col, ci, rowTag, cell)
  if (!state.hasOtherStyle) return css ? ` style="${css}"` : ''
  return formatAttrs([
    css ? { style: css } : null,
    ...state.otherHooks.map((h) => (h.onCopyCellStyle ? h.onCopyCellStyle(row, col) : null)),
  ])
}

function cellHtml(
  state: BuildState,
  cell: Nullable<ICellDataForSheetInterceptor>,
  row: number,
  col: number,
): string {
  if (!state.hasOtherContent) return defaultCellHtml(cell, row, col, state.defaultHook)
  for (const hook of state.hooks) {
    if (!hook.onCopyCellContent) continue
    const value = hook.isDefaultHook
      ? defaultCellHtml(cell, row, col, state.defaultHook)
      : hook.onCopyCellContent(row, col)
    if (value) return value
  }
  return ''
}

function writeCell(
  state: BuildState,
  row: number,
  col: number,
  relRow: number,
  relCol: number,
  merge: IRange | undefined,
  cell: Nullable<ICellDataForSheetInterceptor>,
): string {
  let special: Nullable<ClipboardCell> = null
  for (const hook of state.specialHooks) {
    special = hook.getCellValueBySpecialMatrix ? hook.getCellValueBySpecialMatrix(row, col) : null
    if (special) break
  }
  if (special) {
    const cloned = cloneCellDataWithSpanAndDisplay(special as ICellDataWithSpanAndDisplay)
    const text = clipboardField(cloned)
    if (cloned) {
      delete cloned.displayV
      state.matrix.setValue(relRow, relCol, { ...getEmptyCell(), ...cloned })
    }
    return text
  }
  const raw = state.sheet.getCellRaw(row, col)
  if (!raw && !merge) {
    state.matrix.setValue(relRow, relCol, getEmptyCell())
    return ''
  }
  const base: ICellDataWithSpanAndDisplay = merge
    ? {
        ...(raw ? raw : {}),
        rowSpan: merge.endRow - merge.startRow + 1,
        colSpan: merge.endColumn - merge.startColumn + 1,
      }
    : (raw as ICellDataWithSpanAndDisplay)
  const displayV = cell && cell.v !== null && cell.v !== undefined ? String(cell.v) : undefined
  const text = clipboardField(displayV !== undefined ? { ...base, displayV } : base)
  const cloned = cloneCellDataWithSpanAndDisplay(base)
  if (cloned) {
    delete cloned.displayV
    state.matrix.setValue(relRow, relCol, { ...getEmptyCell(), ...cloned })
  }
  return text
}

function buildRow(state: BuildState, row: number, relRow: number, startCol: number): { plain: string; html: string } {
  const rowStyle = state.sheet.getRowStyle(row)
  let rowTag = 0
  if (rowStyle) {
    const seen = state.rowTags.get(rowStyle)
    rowTag = seen !== undefined ? seen : state.nextRowTag
    if (seen === undefined) {
      state.nextRowTag += 1
      state.rowTags.set(rowStyle, rowTag)
    }
  }
  const plainCells = new Array<string>(state.cols.length)
  const tdParts: string[] = []
  for (let ci = 0; ci < state.cols.length; ci += 1) {
    const col = state.cols[ci]
    if (col === undefined) continue
    const key = state.hasMerges ? `${row}:${col}` : ''
    if (state.hasMerges && state.merges.covered.has(key)) {
      state.matrix.setValue(relRow, col - startCol, getEmptyCell())
      plainCells[ci] = ''
      if (!state.htmlSkip.has(key)) {
        const attrs = cellAttrs(state, row, col, ci, rowTag, state.sheet.getCell(row, col), undefined)
        tdParts.push(`<td${attrs}></td>`)
      }
      continue
    }
    const merge = state.hasMerges ? state.merges.topLeft.get(key) : undefined
    if (merge) {
      for (let mr = merge.startRow; mr <= merge.endRow; mr += 1) {
        for (let mc = merge.startColumn; mc <= merge.endColumn; mc += 1) {
          state.htmlSkip.add(`${mr}:${mc}`)
        }
      }
    }
    const cell = state.sheet.getCell(row, col)
    plainCells[ci] = writeCell(state, row, col, relRow, col - startCol, merge, cell)
    const attrs = cellAttrs(state, row, col, ci, rowTag, cell, merge)
    tdParts.push(`<td${attrs}>${cellHtml(state, cell, row, col)}</td>`)
  }
  const trAttrs = state.hasOtherRow
    ? formatAttrs(state.hooks.map((h) => (h.onCopyRow ? h.onCopyRow(row) : null)))
    : ` style="height: ${state.sheet.getRowHeight(row)}px;"`
  return { plain: plainCells.join('\t'), html: `<tr${trAttrs}>${tdParts.join('')}</tr>` }
}

function setupBuild(sheet: Worksheet, hooks: CopyHook[], range: IRange): BuildState {
  const cols: number[] = []
  for (let c = range.startColumn; c <= range.endColumn; c += 1) cols.push(c)
  const otherHooks = hooks.filter((h) => !h.isDefaultHook)
  const merges = collectMerges(sheet, range)
  return {
    sheet,
    hooks,
    defaultHook: hooks.find((h) => h.isDefaultHook),
    otherHooks,
    specialHooks: hooks.filter((h) => Boolean(h.getCellValueBySpecialMatrix)),
    hasOtherStyle: otherHooks.some((h) => Boolean(h.onCopyCellStyle)),
    hasOtherContent: otherHooks.some((h) => Boolean(h.onCopyCellContent)),
    hasOtherRow: otherHooks.some((h) => Boolean(h.onCopyRow)),
    cols,
    merges,
    hasMerges: merges.topLeft.size > 0 || merges.covered.size > 0,
    htmlSkip: new Set<string>(),
    styleAt: createStyleCache(sheet, cols),
    rowTags: new WeakMap<object, number>(),
    nextRowTag: 1,
    matrix: new ObjectMatrix<ICellData>(),
  }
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
  return {
    copyId,
    plain: plainLines.join('\n'),
    html,
    matrixFragment: state.matrix,
    discreteRange: { rows, cols: state.cols },
  }
}

function beginCopy(sheet: Worksheet, unitId: string, subUnitId: string, range: IRange, hooks: CopyHook[], copyType: string) {
  for (const hook of hooks) hook.onBeforeCopy?.(unitId, subUnitId, range, copyType)
  return { excluded: filteredSet(hooks, unitId, subUnitId, range), state: setupBuild(sheet, hooks, range) }
}

export function buildCopySync(sheet: Worksheet, unitId: string, subUnitId: string, range: IRange, hooks: CopyHook[], copyType: string): CopyContent {
  const { excluded, state } = beginCopy(sheet, unitId, subUnitId, range, hooks, copyType)
  try {
    const rows: number[] = []
    const plainLines: string[] = []
    const htmlRows: string[] = []
    for (let r = range.startRow; r <= range.endRow; r += 1) {
      if (excluded.has(r)) continue
      const built = buildRow(state, r, rows.length, range.startColumn)
      rows.push(r)
      plainLines.push(built.plain)
      htmlRows.push(built.html)
    }
    return finishCopy(state, rows, plainLines, htmlRows)
  } finally {
    for (const hook of hooks) hook.onAfterCopy?.()
  }
}

export async function buildCopyAsync(
  sheet: Worksheet,
  unitId: string,
  subUnitId: string,
  range: IRange,
  hooks: CopyHook[],
  copyType: string,
  isCurrent: () => boolean,
): Promise<CopyContent | null> {
  const { excluded, state } = beginCopy(sheet, unitId, subUnitId, range, hooks, copyType)
  try {
    const rows: number[] = []
    const plainLines: string[] = []
    const htmlRows: string[] = []
    let sliceStart = performance.now()
    let sinceCheck = 0
    for (let r = range.startRow; r <= range.endRow; r += 1) {
      if (excluded.has(r)) continue
      const built = buildRow(state, r, rows.length, range.startColumn)
      rows.push(r)
      plainLines.push(built.plain)
      htmlRows.push(built.html)
      sinceCheck += 1
      if (sinceCheck >= CHUNK_ROWS) {
        sinceCheck = 0
        if (performance.now() - sliceStart >= CHUNK_MS) {
          await nextMacrotask()
          if (!isCurrent()) return null
          sliceStart = performance.now()
        }
      }
    }
    return finishCopy(state, rows, plainLines, htmlRows)
  } finally {
    for (const hook of hooks) hook.onAfterCopy?.()
  }
}
