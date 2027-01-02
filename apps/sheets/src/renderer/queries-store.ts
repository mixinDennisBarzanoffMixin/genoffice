/**
 * Data › Queries & Connections: what the pane knows about each query in this
 * session (refreshing, failed and why, refreshed when and how many rows), and
 * the queues its reads and writes wait in.
 */

import type { WorkbookQueriesResult } from '../shared/desktop-api'

export type Query = WorkbookQueriesResult[number]

export type QueryFailure =
  | 'blocked'
  | 'room'
  | 'beside'
  | 'locked'
  | 'insecure'
  | 'unreachable'
  | 'tooLarge'
  | 'status'
  | 'notTable'
  | 'missing'
  | 'empty'
  | 'target'
  | 'table'
  | 'occupied'
  | 'columns'
  | 'data'

export type QueryState =
  | { readonly phase: 'idle' }
  | { readonly phase: 'refreshing' }
  /// `message` is the data service's own, written for the person who asked.
  | {
      readonly phase: 'failed'
      readonly reason: QueryFailure
      readonly status?: number
      readonly message?: string
    }
  /// `dropped` counts fetched columns the query has no room for.
  | {
      readonly phase: 'done'
      readonly at: number
      readonly rows: number
      readonly dropped: number
      /// The data holds more rows than one query loads.
      readonly truncated: boolean
    }

type Listener = () => void

/// One pane per editor frame: the ribbon's Refresh menu and the pane read and
/// write the same states.
class QueriesStore {
  private open = false
  private states = new Map<string, QueryState>()
  private version = 0
  private listeners = new Set<Listener>()

  subscribe = (listener: Listener): (() => void) => {
    this.listeners.add(listener)
    return () => void this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  isOpen(): boolean {
    return this.open
  }

  toggle(): void {
    this.open = !this.open
    this.emit()
  }

  show(): void {
    this.open = true
    this.emit()
  }

  close(): void {
    this.open = false
    this.emit()
  }

  state(id: string): QueryState {
    const state = this.states.get(id)
    return state ? state : { phase: 'idle' }
  }

  set(id: string, state: QueryState): void {
    this.states.set(id, state)
    this.emit()
  }

  private writing: Promise<unknown> = Promise.resolve()

  private reading: Promise<unknown> = Promise.resolve()

  /// Project data is read one query at a time: the data service admits few calls at once on a connection.
  read<T>(work: () => Promise<T>): Promise<T> {
    const next = this.reading.then(work, work)
    this.reading = next
    return next
  }

  private waiting = 0

  /// Whether nothing is writing its rows or waits to.
  get idle(): boolean {
    return this.waiting === 0
  }

  /// Rows land one query at a time: a row insert moves what the next one reads.
  write<T>(work: () => Promise<T>): Promise<T> {
    this.waiting += 1
    const next = this.writing.then(work, work).finally(() => {
      this.waiting -= 1
    })
    this.writing = next
    return next
  }

  /// Waits until no refresh, undo or redo is writing its rows, then for `settle`, and for both again when a refresh began
  /// meanwhile: a save or a reopen in the middle would hold half of the rows.
  async landed<T>(settle: () => Promise<T>): Promise<T> {
    const last = this.writing
    await Promise.allSettled([last])
    const value = await settle()
    return last === this.writing ? value : this.landed(settle)
  }

  /// Writes at once the rows the running refresh, undo or redo still has to write; null when there is none.
  rest: (() => void) | null = null

  /// Such an action must not see some of the rows and miss the others.
  landRest(): void {
    this.rest?.()
  }

  private file: string | undefined

  /// The workbook's session changed. A save reopens the same file, which keeps
  /// the pane and its states.
  reopened(file: string | undefined): void {
    if (file !== this.file) {
      this.states.clear()
      this.open = false
    }
    this.file = file
    this.emit()
  }

  private emit(): void {
    this.version += 1
    for (const listener of this.listeners) listener()
  }
}

export const queriesStore = new QueriesStore()

/// `work`, for an action that reads cells before it writes: a running refresh first writes all its rows.
export const overWholeRows =
  <A extends unknown[], R>(work: (...args: A) => R) =>
  (...args: A): R => {
    queriesStore.landRest()
    return work(...args)
  }
