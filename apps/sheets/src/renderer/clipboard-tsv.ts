/**
 * Clipboard plain-text interop and non-blocking copy hook installation.
 *
 * Wraps Univer's clipboard service so default copies and cuts run through the
 * single-pass chunked builder (`clipboard-copy.ts`) with Excel TSV conventions,
 * opens a promise-backed `ClipboardItem` write at key-press so browser user
 * activation holds past 5s, cancels cleanly on mid-copy sheet edits, finishes
 * across sheet switches, makes concurrent pastes wait for the new copy (in-tab
 * and across open workbook tabs via BroadcastChannel), and shows a status note
 * when a copy runs longer than 500 ms.
 */
import {
  CellValueType,
  CommandType,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
  extractPureTextFromCell,
  type ICellData,
  type ICommandInfo,
  type IRange,
  type Nullable,
  type Workbook,
  type Worksheet,
} from '@univerjs/core'
import {
  IClipboardInterfaceService,
  ISheetClipboardService,
  PREDEFINED_HOOK_NAME_COPY,
  PREDEFINED_HOOK_NAME_PASTE,
} from '@univerjs/preset-sheets-core'
import { SheetsSelectionsService } from '@univerjs/sheets'

import { buildCopyAsync, buildCopySync, type CopyContent, type CopyHook } from './clipboard-copy'
import { journalSuppression, type UniverRuntime } from './univer-state'

export type ClipboardCell = ICellData & {
  displayV?: string | undefined
  rowSpan?: number | undefined
  colSpan?: number | undefined
}

interface CopyOptions {
  copyType?: string
  copyHookType?: string
}

interface CopyCache {
  set(copyId: string, entry: { unitId: string; subUnitId: string; range: { rows: number[]; cols: number[] }; matrix: CopyContent['matrixFragment']; copyType: string }): void
}

interface ClipboardService {
  copy(options?: CopyOptions): Promise<boolean>
  paste(item: ClipboardItem, pasteType?: string): Promise<boolean>
  legacyPaste(html?: string, text?: string, files?: File[]): Promise<boolean>
  pasteByCopyId(copyId: string, pasteType?: string): Promise<boolean>
  generateCopyContent(workbookId: string, worksheetId: string, range: IRange, options?: CopyOptions): CopyContent | null | undefined
  getClipboardHooks(): CopyHook[]
  copyContentCache(): CopyCache
}

interface ClipboardIo {
  write(text: string, html?: string, customData?: Record<string, string>): Promise<void>
  read(): Promise<ClipboardItem[]>
}

interface PendingWrite {
  resolve(content: CopyContent): void
  abort(): void
  settled: Promise<boolean>
}

interface CopyJob {
  workbook: Workbook
  sheet: Worksheet
  range: IRange
  options: CopyOptions | undefined
  pendingWrite: PendingWrite | null
  seq: number
}

const PROGRESS_MS = 500
const REMOTE_TIMEOUT_MS = 30_000
const CHANNEL_NAME = 'veritly-sheets-copy'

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
        : typeof cell.v === 'string'
          ? cell.v
          : extractPureTextFromCell(cell)
  const normalized = text.replace(/\r\n|\r/g, '\n')
  return /[\t\n"]/.test(normalized) ? `"${normalized.replace(/"/g, '""')}"` : normalized
}

function openKeypressClipboardWrite(): PendingWrite | null {
  if (typeof navigator === 'undefined' || !navigator.clipboard || typeof navigator.clipboard.write !== 'function' || typeof ClipboardItem === 'undefined') {
    return null
  }
  let resPlain: (blob: Blob) => void = () => {}
  let rejPlain: (err: unknown) => void = () => {}
  let resHtml: (blob: Blob) => void = () => {}
  let rejHtml: (err: unknown) => void = () => {}
  const plainBlob = new Promise<Blob>((res, rej) => { resPlain = res; rejPlain = rej })
  const htmlBlob = new Promise<Blob>((res, rej) => { resHtml = res; rejHtml = rej })
  plainBlob.catch(() => {})
  htmlBlob.catch(() => {})
  const settled = navigator.clipboard
    .write([new ClipboardItem({ 'text/plain': plainBlob, 'text/html': htmlBlob })])
    .then(() => true, () => false)
  return {
    resolve: (content) => {
      resPlain(new Blob([content.plain], { type: 'text/plain' }))
      resHtml(new Blob([content.html], { type: 'text/html' }))
    },
    abort: () => {
      const err = new Error('copy aborted')
      rejPlain(err)
      rejHtml(err)
    },
    settled,
  }
}

function createCrossTabSync() {
  if (typeof BroadcastChannel === 'undefined') {
    return { start: (_id: string) => {}, done: (_id: string) => {}, hasActive: () => false, waitAll: async () => {}, dispose: () => {} }
  }
  const channel = new BroadcastChannel(CHANNEL_NAME)
  const pending = new Map<string, { timer: ReturnType<typeof setTimeout>; wait: Promise<void>; done: () => void }>()
  let closed = false
  const clear = (id: string) => {
    const entry = pending.get(id)
    if (!entry) return
    clearTimeout(entry.timer)
    pending.delete(id)
    entry.done()
  }
  channel.onmessage = (event: MessageEvent<{ type?: string; id?: string }>) => {
    const data = event.data
    if (!data || typeof data.id !== 'string') return
    if (data.type === 'copy-done') {
      clear(data.id)
      return
    }
    if (data.type === 'copy-start' && !pending.has(data.id)) {
      let done = () => {}
      const wait = new Promise<void>((resolve) => {
        done = resolve
      })
      const id = data.id
      pending.set(id, { timer: setTimeout(() => clear(id), REMOTE_TIMEOUT_MS), wait, done })
    }
  }
  return {
    start: (id: string) => { if (!closed) channel.postMessage({ type: 'copy-start', id }) },
    done: (id: string) => { if (!closed) channel.postMessage({ type: 'copy-done', id }) },
    hasActive: () => pending.size > 0,
    waitAll: async () => {
      if (pending.size > 0) await Promise.all([...pending.values()].map((item) => item.wait))
    },
    dispose: () => {
      closed = true
      for (const id of [...pending.keys()]) clear(id)
      channel.close()
    },
  }
}

function watchMutations(commands: ICommandService, workbookId: string, worksheetId: string, onMutate: () => void) {
  return commands.onCommandExecuted((cmd: ICommandInfo, options) => {
    if (journalSuppression.active || cmd.type !== CommandType.MUTATION) return
    if (options && 'applyFormulaCalculationResult' in options && options.applyFormulaCalculationResult) return
    if (cmd.id.startsWith('formula.mutation.') || cmd.id.includes('auto-height')) return
    const params = cmd.params as { unitId?: string; subUnitId?: string } | undefined
    if (!params || params.unitId !== workbookId) return
    if (params.subUnitId && params.subUnitId !== worksheetId) return
    onMutate()
  })
}

export function installTsvClipboardFix(
  runtime: UniverRuntime,
  setMessage?: (message: string) => void,
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const instanceService = injector.get(IUniverInstanceService)
  const selectionService = injector.get(SheetsSelectionsService)
  const commandService = injector.get(ICommandService)
  const clipboardIo = injector.get(IClipboardInterfaceService) as unknown as ClipboardIo
  const clipboardService = injector.get(ISheetClipboardService) as unknown as ClipboardService

  const originalGenerate = clipboardService.generateCopyContent.bind(clipboardService)
  const originalCopy = clipboardService.copy.bind(clipboardService)
  const originalPaste = clipboardService.paste.bind(clipboardService)
  const originalLegacyPaste = clipboardService.legacyPaste.bind(clipboardService)
  const originalPasteByCopyId = clipboardService.pasteByCopyId.bind(clipboardService)
  const originalWrite = clipboardIo.write.bind(clipboardIo)
  const originalRead = clipboardIo.read.bind(clipboardIo)

  const notify = (msg: string) => {
    if (setMessage) setMessage(msg)
  }
  const remote = createCrossTabSync()

  let stashed: { workbookId: string; worksheetId: string; content: CopyContent } | null = null
  let skipNextWrite = false
  let activeSeq = 0
  let inFlight: Promise<CopyContent | null> | null = null

  clipboardIo.write = async (text, html, customData) => {
    if (skipNextWrite) {
      skipNextWrite = false
      return
    }
    return originalWrite(text, html, customData)
  }
  clipboardIo.read = async () => {
    if (inFlight) await inFlight
    else if (remote.hasActive()) await remote.waitAll()
    return originalRead()
  }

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
    return buildCopySync({ sheet, unitId: workbookId, subUnitId: worksheetId, range, hooks: clipboardService.getClipboardHooks(), copyType })
  }

  const commitCopy = async (job: CopyJob, content: CopyContent, copyType: string): Promise<boolean> => {
    const workbookId = job.workbook.getUnitId()
    const worksheetId = job.sheet.getSheetId()
    let written = false
    if (job.pendingWrite) {
      job.pendingWrite.resolve(content)
      written = await job.pendingWrite.settled
    }
    const cur = selectionService.getCurrentLastSelection()?.range
    const sameSelection =
      job.workbook.getActiveSheet() === job.sheet &&
      cur !== undefined &&
      cur.startRow === job.range.startRow &&
      cur.endRow === job.range.endRow &&
      cur.startColumn === job.range.startColumn &&
      cur.endColumn === job.range.endColumn
    if (sameSelection) {
      stashed = { workbookId, worksheetId, content }
      skipNextWrite = written
      try {
        const ok = await originalCopy(job.options)
        return written || ok
      } finally {
        skipNextWrite = false
        if (stashed && stashed.content === content) stashed = null
      }
    }
    clipboardService.copyContentCache().set(content.copyId, {
      unitId: workbookId,
      subUnitId: worksheetId,
      range: content.discreteRange,
      matrix: content.matrixFragment,
      copyType,
    })
    if (written) return true
    try {
      await originalWrite(content.plain, content.html)
      return true
    } catch {
      return false
    }
  }

  const runAsyncCopy = async (job: CopyJob): Promise<CopyContent | null> => {
    const workbookId = job.workbook.getUnitId()
    const worksheetId = job.sheet.getSheetId()
    const copyType = job.options && job.options.copyType ? job.options.copyType : 'COPY'
    const token = `${workbookId}:${job.seq}:${Date.now()}`
    let mutated = false
    let noticed = false
    let keepMessage = false
    const timer = setTimeout(() => {
      noticed = true
      notify(copyType === 'CUT' ? 'Cutting selection…' : 'Copying selection…')
    }, PROGRESS_MS)
    const watch = watchMutations(commandService, workbookId, worksheetId, () => {
      mutated = true
    })
    remote.start(token)
    try {
      const content = await buildCopyAsync(
        { sheet: job.sheet, unitId: workbookId, subUnitId: worksheetId, range: job.range, hooks: clipboardService.getClipboardHooks(), copyType },
        () => activeSeq === job.seq && !mutated,
      )
      if (!content || mutated || activeSeq !== job.seq) {
        if (job.pendingWrite) job.pendingWrite.abort()
        if (mutated && activeSeq === job.seq) {
          keepMessage = true
          notify(
            copyType === 'CUT'
              ? 'Cut cancelled because the sheet changed while cutting — press Ctrl+X again.'
              : 'Copy cancelled because the sheet changed while copying — press Ctrl+C again.',
          )
        }
        return null
      }
      const written = await commitCopy(job, content, copyType)
      if (!written) {
        keepMessage = true
        notify('Copy did not reach the system clipboard — click the sheet and press Ctrl+C again.')
      }
      return content
    } finally {
      clearTimeout(timer)
      watch.dispose()
      remote.done(token)
      if (noticed && !keepMessage && activeSeq === job.seq) notify('')
    }
  }

  clipboardService.copy = async (options) => {
    const copyHookType = options && options.copyHookType ? options.copyHookType : PREDEFINED_HOOK_NAME_COPY.DEFAULT_COPY
    if (copyHookType !== PREDEFINED_HOOK_NAME_COPY.DEFAULT_COPY) return originalCopy(options)
    const selection = selectionService.getCurrentLastSelection()
    const workbook = instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
    const sheet = workbook ? workbook.getActiveSheet() : null
    if (!selection || !workbook || !sheet) return originalCopy(options)

    const seq = activeSeq + 1
    activeSeq = seq
    // Open the clipboard write synchronously inside the user gesture before any await.
    const pendingWrite = openKeypressClipboardWrite()
    const job = runAsyncCopy({ workbook, sheet, range: selection.range, options, pendingWrite, seq })
    inFlight = job
    try {
      return (await job) !== null
    } finally {
      if (inFlight === job) inFlight = null
    }
  }

  const waitAndPaste = async (pasteType: string | undefined, fallback: () => Promise<boolean>): Promise<boolean> => {
    if (inFlight) {
      const copied = await inFlight
      if (!copied) return false
      return originalPasteByCopyId(copied.copyId, pasteType ? pasteType : PREDEFINED_HOOK_NAME_PASTE.DEFAULT_PASTE)
    }
    if (remote.hasActive()) {
      await remote.waitAll()
      const items = await clipboardIo.read()
      if (items.length > 0 && items[0]) {
        return originalPaste(items[0], pasteType ? pasteType : PREDEFINED_HOOK_NAME_PASTE.DEFAULT_PASTE)
      }
    }
    return fallback()
  }

  clipboardService.paste = (item, pasteType) => waitAndPaste(pasteType, () => originalPaste(item, pasteType))
  clipboardService.legacyPaste = (html, text, files) =>
    waitAndPaste(PREDEFINED_HOOK_NAME_PASTE.DEFAULT_PASTE, () => originalLegacyPaste(html, text, files))
  clipboardService.pasteByCopyId = (copyId, pasteType) =>
    waitAndPaste(pasteType, () => originalPasteByCopyId(copyId, pasteType))

  return {
    dispose: () => {
      activeSeq += 1
      stashed = null
      inFlight = null
      skipNextWrite = false
      remote.dispose()
      Object.assign(clipboardIo, { write: originalWrite, read: originalRead })
      Object.assign(clipboardService, {
        generateCopyContent: originalGenerate,
        copy: originalCopy,
        paste: originalPaste,
        legacyPaste: originalLegacyPaste,
        pasteByCopyId: originalPasteByCopyId,
      })
    },
  }
}
