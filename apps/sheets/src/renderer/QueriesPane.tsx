/**
 * Data › Queries & Connections task pane, docked on the right like the
 * comments pane so the grid stays usable beside it. One row per query: its
 * kind, name, where it loads, how many rows, and this session's refresh state.
 * Selecting a row jumps to its cells and shows what can be done with it; an
 * action that cannot work for a query is not offered, and someone who can
 * only view gets the list without actions.
 */
import { useEffect, useState, useSyncExternalStore } from 'react'
import { Add16Regular, ArrowSync16Regular } from '@fluentui/react-icons'

import type {
  ProjectSources,
  ProjectTables,
  WorkbookConnection,
  WorkbookQueriesResult,
} from '../shared/desktop-api'
import { useI18n } from './i18n/locale'
import { queriesStore, type QueryState } from './queries-store'
import { connectionOf, type QueryPlace } from './query-place'
import { QueriesPicker, type ProjectChoice } from './QueriesPicker'
import { failureText, QueryRow, type QuerySection } from './QueryRow'

export function QueriesPane({
  readonly,
  load,
  connections,
  reload,
  onRefresh,
  onLocate,
  onGo,
  onRead,
  onDelete,
  listSources,
  listTables,
  selected: selection,
  onAdd,
  onTie,
}: {
  readonly readonly: boolean
  /// The workbook's queries, read when the pane opens and after a save.
  readonly load: () => Promise<WorkbookQueriesResult>
  readonly connections: readonly WorkbookConnection[]
  /// Changes when the listing must be read again (a new workbook, a save).
  readonly reload: unknown
  readonly onRefresh: (id: string, connection: WorkbookConnection) => Promise<unknown>
  /// The A1 range a query's rows fill now; null when the sheet no longer holds them.
  readonly onLocate: (place: QueryPlace) => string | null
  /// Returns an error message, or null on success (Go To's resolver).
  readonly onGo: (ref: string) => string | null
  /// The first cells of a range, as the grid shows them.
  readonly onRead: (sheet: string, range: string, rows: number, columns: number) => string[][]
  /// Removes the query from the workbook at the next save; its rows stay.
  readonly onDelete: (id: string) => void
  /// The project's data connections; null where the editor has no project.
  readonly listSources: () => Promise<ProjectSources>
  readonly listTables: (source: string) => Promise<ProjectTables>
  /// The selected cell, `C4`.
  readonly selected: string
  /// Loads project data as a new query and saves it into the workbook.
  readonly onAdd: (choice: ProjectChoice) => Promise<QueryState>
  /// Ties a database connection of the file to project data, refreshes and saves it.
  readonly onTie: (
    query: WorkbookQueriesResult[number],
    data: ProjectChoice['data'],
  ) => Promise<QueryState>
}): React.JSX.Element | null {
  const { t } = useI18n()
  useSyncExternalStore(queriesStore.subscribe, queriesStore.getVersion)
  const open = queriesStore.isOpen()
  const [queries, setQueries] = useState<WorkbookQueriesResult | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [selected, setSelected] = useState<string | null>(null)
  const [section, setSection] = useState<QuerySection>(null)
  const [sources, setSources] = useState<ProjectSources>(null)
  /// 'new', or the database query being tied.
  const [picking, setPicking] = useState<string | null>(null)

  useEffect(() => {
    if (!open || readonly) return
    let alive = true
    listSources().then(
      (found) => alive && setSources(found),
      (err: unknown) => alive && setError(err instanceof Error ? err.message : String(err)),
    )
    return () => {
      alive = false
    }
    // read once per open and workbook
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, readonly, reload])

  useEffect(() => {
    if (!open) return
    let alive = true
    load().then(
      (result) => {
        if (!alive) return
        setQueries(result)
        setError(null)
      },
      (err: unknown) => alive && setError(err instanceof Error ? err.message : String(err)),
    )
    return () => {
      alive = false
    }
    // read once per open and per workbook or save
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, reload])

  if (!open) return null

  const rows = (queries ?? []).map((query, index) => {
    const connection = connectionOf(query, connections)
    // the ribbon's Refresh menu keys its states the same way
    const id = `connection:${query.id}`
    const state = queriesStore.state(id)
    const found = query.destination ? onLocate(query.destination) : null
    // What the file says, when the sheet no longer holds the query.
    const range = query.destination ? (found === null ? query.destination.range : found) : undefined
    return { id, index, query, connection, state, range, found }
  })
  const refreshable = readonly ? [] : rows.filter((row) => row.connection)
  const busy = rows.some((row) => row.state.phase === 'refreshing')

  const refresh = (row: (typeof rows)[number]): void => {
    if (!row.connection || row.state.phase === 'refreshing') return
    void onRefresh(row.id, row.connection)
  }

  const connected = !readonly && sources && sources.length > 0 ? sources : null

  const pick = async (choice: ProjectChoice): Promise<string | null> => {
    const tying = rows.find((row) => row.query.id === picking)
    const state = tying ? await onTie(tying.query, choice.data) : await onAdd(choice)
    const message = failureText(t, state, undefined)
    if (message === null) setPicking(null)
    return message
  }

  return (
    <aside className="queries-pane" aria-label={t('appQueriesConnections')}>
      <header>
        <span className="qp-title" title={t('appQueriesConnections')}>
          {t('appQueriesConnections')}
        </span>
        <button
          type="button"
          className="qp-close"
          aria-label={t('dlgClose')}
          onClick={() => queriesStore.close()}
        >
          ×
        </button>
      </header>
      {(connected || refreshable.length > 0) && (
        <div className="qp-toolbar">
          {connected && (
            <button type="button" className="qp-button" onClick={() => setPicking('new')}>
              <Add16Regular />
              {t('appQueriesNew')}
            </button>
          )}
          {refreshable.length > 0 && (
            <button
              type="button"
              className="qp-button"
              disabled={busy}
              onClick={() => refreshable.forEach(refresh)}
            >
              <ArrowSync16Regular className={busy ? 'qp-spin' : ''} />
              {t('appQueriesRefreshAll')}
            </button>
          )}
        </div>
      )}
      {connected && picking !== null && (
        <QueriesPicker
          key={picking}
          sources={connected}
          tables={listTables}
          {...(picking === 'new' ? { cell: selection } : {})}
          onPick={pick}
          onCancel={() => setPicking(null)}
        />
      )}
      <div
        hidden={picking !== null}
        className="qp-list"
        role="listbox"
        aria-label={t('appQueriesConnections')}
      >
        {queries?.length === 0 && <p className="qp-empty">{t('appQueriesEmpty')}</p>}
        {error && (
          <p className="qp-empty qp-error" role="alert">
            {t('dlgQueriesError', { error })}
          </p>
        )}
        {rows.map((row) => (
          <QueryRow
            key={row.id}
            row={row}
            active={selected === row.id}
            section={section}
            readonly={readonly}
            sources={sources}
            connected={connected !== null}
            onSelect={() => setSelected(row.id)}
            setSection={setSection}
            onGo={onGo}
            onRefresh={() => refresh(row)}
            onTie={() => setPicking(row.query.id)}
            onDelete={() => {
              setSection(null)
              setSelected(null)
              onDelete(row.query.id)
              setQueries((list) =>
                list ? list.filter((query) => query.id !== row.query.id) : list,
              )
            }}
            onRead={onRead}
          />
        ))}
      </div>
    </aside>
  )
}
