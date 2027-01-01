/**
 * Clipboard plain-text interop and non-blocking copy hook installation.
 *
 * Univer's copy joins raw cell text with tabs — booleans land as 1/0 and
 * embedded newlines go out unquoted (as bare \r), so Excel/Numbers/scripts
 * mis-parse the paste. It also serializes large ranges synchronously with
 * redundant cell reads and uncached style composition. Wrap the clipboard
 * service so default copies and cuts run through the single-pass chunked
 * builder (`clipboard-copy.ts`) with Excel TSV conventions.
 */
import {
  CellValueType,
  IUniverInstanceService,
  UniverInstanceType,
  extractPureTextFromCell,
  type ICellData,
  type IRange,
  type Nullable,
  type Workbook,
} from '@univerjs/core'
import { ISheetClipboardService, PREDEFINED_HOOK_NAME_COPY } from '@univerjs/preset-sheets-core'
import { SheetsSelectionsService } from '@univerjs/sheets'

import { buildCopyAsync, buildCopySync, type CopyContent, type CopyHook } from './clipboard-copy'
import type { UniverRuntime } from './univer-state'

export type ClipboardCell = ICellData & {
  displayV?: string | undefined
  rowSpan?: number | undefined
  colSpan?: number | undefined
}

interface CopyOptions {
  copyType?: string
  copyHookType?: string
}

interface ClipboardService {
  copy(options?: CopyOptions): Promise<boolean>
  generateCopyContent(
    workbookId: string,
    worksheetId: string,
    range: IRange,
    options?: CopyOptions,
  ): CopyContent | null | undefined
  getClipboardHooks(): CopyHook[]
}

/// One TSV field: booleans as TRUE/FALSE, newlines normalized to \n, and
/// CSV-style quoting when the text carries tabs/newlines/quotes.
export function clipboardField(cell: Nullable<ClipboardCell>): string {
  if (!cell) return ''
  if (
    cell.t === CellValueType.BOOLEAN &&
    (cell.v === null || cell.v === undefined || cell.v === '')
  ) {
    return ''
  }
  const text =
    cell.t === CellValueType.BOOLEAN
      ? Number(cell.v) === 0
        ? 'FALSE'
        : 'TRUE'
      : cell.displayV !== undefined
        ? cell.displayV
        : // extractPureTextFromCell strips \r line breaks — keep string values
          // verbatim so embedded newlines survive to be quoted below
          typeof cell.v === 'string'
          ? cell.v
          : extractPureTextFromCell(cell)
  // Only normalize line endings: trailing newlines are significant cell
  // content and must survive (quoted) instead of being stripped.
  const normalized = text.replace(/\r\n|\r/g, '\n')
  return /[\t\n"]/.test(normalized) ? `"${normalized.replace(/"/g, '""')}"` : normalized
}

/// The whole plain-text clipboard slice: fields per (row, column) of the
/// copied discrete range (absolute coordinates, filtered rows already gone).
export function plainTextFromCells(
  rows: readonly number[],
  columns: readonly number[],
  cellAt: (row: number, column: number) => Nullable<ClipboardCell>,
): string {
  return rows
    .map((row) => columns.map((column) => clipboardField(cellAt(row, column))).join('\t'))
    .join('\n')
}

export function installTsvClipboardFix(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const instanceService = injector.get(IUniverInstanceService)
  const selectionService = injector.get(SheetsSelectionsService)
  const clipboardService = injector.get(ISheetClipboardService) as unknown as ClipboardService
  const originalGenerate = clipboardService.generateCopyContent.bind(clipboardService)
  const originalCopy = clipboardService.copy.bind(clipboardService)

  let stashed: { workbookId: string; worksheetId: string; content: CopyContent } | null = null
  let activeSeq = 0

  clipboardService.generateCopyContent = (workbookId, worksheetId, range, options) => {
    if (stashed && stashed.workbookId === workbookId && stashed.worksheetId === worksheetId) {
      const hit = stashed.content
      stashed = null
      return hit
    }
    const copyHookType = options && options.copyHookType ? options.copyHookType : PREDEFINED_HOOK_NAME_COPY.DEFAULT_COPY
    if (copyHookType !== PREDEFINED_HOOK_NAME_COPY.DEFAULT_COPY) {
      return originalGenerate(workbookId, worksheetId, range, options)
    }
    const sheet = instanceService.getUniverSheetInstance(workbookId)?.getSheetBySheetId(worksheetId)
    if (!sheet) return originalGenerate(workbookId, worksheetId, range, options)
    const copyType = options && options.copyType ? options.copyType : 'COPY'
    return buildCopySync(sheet, workbookId, worksheetId, range, clipboardService.getClipboardHooks(), copyType)
  }

  clipboardService.copy = async (options) => {
    const copyHookType = options && options.copyHookType ? options.copyHookType : PREDEFINED_HOOK_NAME_COPY.DEFAULT_COPY
    if (copyHookType !== PREDEFINED_HOOK_NAME_COPY.DEFAULT_COPY) {
      return originalCopy(options)
    }
    const selection = selectionService.getCurrentLastSelection()
    const workbook = instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
    const sheet = workbook ? workbook.getActiveSheet() : null
    if (!selection || !workbook || !sheet) return originalCopy(options)

    const workbookId = workbook.getUnitId()
    const worksheetId = sheet.getSheetId()
    const copyType = options && options.copyType ? options.copyType : 'COPY'
    const seq = activeSeq + 1
    activeSeq = seq
    const content = await buildCopyAsync(
      sheet,
      workbookId,
      worksheetId,
      selection.range,
      clipboardService.getClipboardHooks(),
      copyType,
      () => activeSeq === seq && workbook.getActiveSheet() === sheet,
    )
    if (!content) return false
    stashed = { workbookId, worksheetId, content }
    try {
      return await originalCopy(options)
    } finally {
      if (stashed && stashed.content === content) stashed = null
    }
  }

  return {
    dispose: () => {
      activeSeq += 1
      stashed = null
      clipboardService.generateCopyContent = originalGenerate
      clipboardService.copy = originalCopy
    },
  }
}
