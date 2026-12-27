/**
 * Data › Queries & Connections task pane, docked on the right like the
 * comments pane so the grid stays usable beside it. One row per query: its
 * kind, name, where it loads, how many rows, and this session's refresh state.
 * Selecting a row jumps to its cells and shows what can be done with it; an
 * action that cannot work for a query is not offered, and someone who can
 * only view gets the list without actions.
 */
import { useEffect, useState, useSyncExternalStore } from 'react'
import {
  Add16Regular,
  ArrowSync16Regular,
  Database16Regular,
  DocumentTable16Regular,
  Globe16Regular,
  PlugConnected16Regular,
  TableLightning16Regular,
} from '@fluentui/react-icons'
import { dataRows } from '@genoffice/xlsx-gateway/gateway/xlsx-connections'

import type { ProjectSources, ProjectTables, WorkbookConnection, WorkbookQueriesResult } from '../shared/desktop-api'
import { useI18n } from './i18n/locale'
import {
  connectionOf,
  qualifiedRange,
  queriesStore,
  type QueryPlace,
  type QueryFailure,
  type QueryState,
} from './queries'
import { QueriesPicker, type ProjectChoice } from './QueriesPicker'

const KIND_ICON = {
  powerQuery: TableLightning16Regular,
  web: Globe16Regular,
  text: DocumentTable16Regular,
  database: Database16Regular,
  other: PlugConnected16Regular,
  project: Database16Regular,
} as const

const KIND_KEY = {
  powerQuery: 'dlgQueriesKindPowerQuery',
  web: 'dlgQueriesKindWeb',
  text: 'dlgQueriesKindText',
  database: 'dlgQueriesKindDatabase',
  other: 'dlgQueriesKindOther',
  project: 'appQueriesKindProject',
} as const

const FAILURE_KEY = {
  blocked: 'appQueriesFailBlocked',
  insecure: 'appQueriesFailInsecure',
  unreachable: 'appQueriesFailUnreachable',
  tooLarge: 'appQueriesFailTooLarge',
  status: 'appQueriesFailStatus',
  notTable: 'appQueriesFailNotTable',
  missing: 'appQueriesFailMissing',
  empty: 'appQueriesFailEmpty',
  target: 'appQueriesFailTarget',
  table: 'appQueriesFailTable',
  room: 'appQueriesFailRoom',
  beside: 'appQueriesFailBeside',
  locked: 'appQueriesFailLocked',
  occupied: 'appQueriesFailOccupied',
  columns: 'appQueriesFailColumns',
} as const satisfies Record<Exclude<QueryFailure, 'data'>, string>

/// Rows a preview reads from the grid.
const PREVIEW_ROWS = 6
const PREVIEW_COLUMNS = 4

function host(source: string | undefined): string {
  if (!source || !URL.canParse(source)) return source ? source : ''
  return new URL(source).host
}

/// `Sales!A1:C4`, quoted only where Excel would need it.
function place(sheet: string, range: string): string {
  return /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(sheet) ? `${sheet}!${range}` : qualifiedRange(sheet, range)
}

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
  readonly onTie: (query: WorkbookQueriesResult[number], data: ProjectChoice['data']) => Promise<QueryState>
}): React.JSX.Element | null {
  const { t } = useI18n()
  useSyncExternalStore(queriesStore.subscribe, queriesStore.getVersion)
  const open = queriesStore.isOpen()
  const [queries, setQueries] = useState<WorkbookQueriesResult | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [selected, setSelected] = useState<string | null>(null)
  const [section, setSection] = useState<'preview' | 'details' | 'delete' | null>(null)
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

  const meta = (row: (typeof rows)[number]): string => {
    const destination = row.query.destination
    if (!destination || !row.range) return t('appQueriesConnectionOnly')
    const count =
      row.found === null ? destination.rows : dataRows(row.found, destination.headerRows, destination.totalsRows)
    const parts = [
      place(destination.sheet, row.range),
      count === 0 ? t('appQueriesNotLoaded') : t(count === 1 ? 'appQueriesRow' : 'appQueriesRows', { rows: count }),
    ]
    if (row.state.phase === 'done') {
      const time = new Date(row.state.at).toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' })
      parts.push(t('appQueriesRefreshedAt', { time }))
      if (row.state.dropped > 0) parts.push(t('appQueriesColumnsLeft', { count: row.state.dropped }))
      if (row.state.truncated) parts.push(t('appQueriesTruncated', { count: row.state.rows }))
    }
    // wraps between the parts, never inside one
    return parts.map((part) => part.replaceAll(' ', '\u00a0')).join(' · ')
  }

  const failure = (state: QueryState, source: string | undefined): string | null => {
    if (state.phase !== 'failed') return null
    if (state.reason === 'data') return state.message ? state.message : null
    return t(FAILURE_KEY[state.reason], { host: host(source), status: state.status ?? '' })
  }
  const connected = !readonly && sources && sources.length > 0 ? sources : null

  /// `Sales database · public.orders`, for a query of the project's data.
  const origin = (connection: WorkbookConnection): string => {
    if (connection.kind === 'web') return connection.source
    const name = sources?.find((item) => item.source === connection.data.source)?.name
    const table = connection.data.table
    return [name, table ? `${table.schema}.${table.table}` : undefined].filter(Boolean).join(' · ')
  }

  const pick = async (choice: ProjectChoice): Promise<string | null> => {
    const tying = rows.find((row) => row.query.id === picking)
    const state = tying ? await onTie(tying.query, choice.data) : await onAdd(choice)
    const message = failure(state, undefined)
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
      <div hidden={picking !== null} className="qp-list" role="listbox" aria-label={t('appQueriesConnections')}>
        {queries?.length === 0 && <p className="qp-empty">{t('appQueriesEmpty')}</p>}
        {error && (
          <p className="qp-empty qp-error" role="alert">
            {t('dlgQueriesError', { error })}
          </p>
        )}
        {rows.map((row) => {
          const Icon = KIND_ICON[row.query.kind]
          const active = selected === row.id
          const reason = failure(row.state, row.connection?.kind === 'web' ? row.connection.source : undefined)
          const destination = row.query.destination
          return (
            <div key={row.id} className={`qp-item${active ? ' selected' : ''}`}>
              <div
                className="qp-row"
                role="option"
                aria-selected={active}
                tabIndex={0}
                onClick={() => {
                  setSelected(row.id)
                  if (destination && row.range) onGo(qualifiedRange(destination.sheet, row.range))
                }}
                onKeyDown={(event) => {
                  if (event.key !== 'Enter' && event.key !== ' ') return
                  event.preventDefault()
                  setSelected(row.id)
                  if (destination && row.range) onGo(qualifiedRange(destination.sheet, row.range))
                }}
              >
                <span className={`qp-kind qp-kind-${row.query.kind}`} data-tip={t(KIND_KEY[row.query.kind])}>
                  <Icon />
                </span>
                <span className="qp-main">
                  <span className="qp-name" title={row.query.name}>
                    {row.query.name}
                  </span>
                  {row.state.phase === 'refreshing' ? (
                    <span className="qp-meta">{t('appQueriesRefreshing')}</span>
                  ) : reason ? (
                    <span className="qp-meta qp-failed" title={reason}>
                      {reason}
                    </span>
                  ) : (
                    <span className="qp-meta" title={meta(row)}>
                      {meta(row)}
                    </span>
                  )}
                </span>
                {!readonly && row.connection && (
                  <button
                    type="button"
                    className="qp-icon-button"
                    aria-label={t('appQueriesRefresh')}
                    data-tip={t('appQueriesRefresh')}
                    disabled={row.state.phase === 'refreshing'}
                    onClick={(event) => {
                      event.stopPropagation()
                      refresh(row)
                    }}
                  >
                    <ArrowSync16Regular className={row.state.phase === 'refreshing' ? 'qp-spin' : ''} />
                  </button>
                )}
              </div>
              {active && !readonly && section !== 'delete' && (
                <div className="qp-actions">
                  {destination && row.range && (
                    <button
                      type="button"
                      className={`qp-link${section === 'preview' ? ' on' : ''}`}
                      aria-pressed={section === 'preview'}
                      onClick={() => setSection(section === 'preview' ? null : 'preview')}
                    >
                      {t('appQueriesPreview')}
                    </button>
                  )}
                  <button
                    type="button"
                    className={`qp-link${section === 'details' ? ' on' : ''}`}
                    aria-pressed={section === 'details'}
                    onClick={() => setSection(section === 'details' ? null : 'details')}
                  >
                    {t('appQueriesDetails')}
                  </button>
                  {connected && row.query.kind === 'database' && destination && row.range && (
                    <button type="button" className="qp-link" onClick={() => setPicking(row.query.id)}>
                      {t('appQueriesTie')}
                    </button>
                  )}
                  {row.query.kind !== 'powerQuery' && !row.query.bound && (
                    <button
                      type="button"
                      className="qp-link danger"
                      disabled={row.state.phase === 'refreshing'}
                      onClick={() => setSection('delete')}
                    >
                      {t('appQueriesDelete')}
                    </button>
                  )}
                </div>
              )}
              {active && !readonly && section === 'delete' && (
                <div className="qp-confirm" role="alert">
                  <span>{t('appQueriesDeleteAsk', { name: row.query.name })}</span>
                  <button
                    type="button"
                    className="qp-button qp-danger"
                    onClick={() => {
                      setSection(null)
                      setSelected(null)
                      onDelete(row.query.id)
                      setQueries((list) => (list ? list.filter((query) => query.id !== row.query.id) : list))
                    }}
                  >
                    {t('appQueriesDelete')}
                  </button>
                  <button type="button" className="qp-button" onClick={() => setSection(null)}>
                    {t('appThreadCancel')}
                  </button>
                </div>
              )}
              {active && !readonly && section === 'preview' && destination && row.range && (
                <Preview cells={onRead(destination.sheet, row.range, PREVIEW_ROWS, PREVIEW_COLUMNS)} />
              )}
              {active && !readonly && section === 'details' && (
                <dl className="qp-details">
                  <dt>{t('appQueriesKind')}</dt>
                  <dd>{t(KIND_KEY[row.query.kind])}</dd>
                  {(row.connection?.kind === 'project' ? origin(row.connection) : row.query.source) && (
                    <>
                      <dt>{t('appQueriesSource')}</dt>
                      <dd
                        className="qp-source"
                        title={row.connection?.kind === 'project' ? origin(row.connection) : row.query.source}
                      >
                        {row.connection?.kind === 'project' ? origin(row.connection) : row.query.source}
                      </dd>
                    </>
                  )}
                  <dt>{t('appQueriesLoadsTo')}</dt>
                  <dd>
                    {destination && row.range
                      ? [destination.table, place(destination.sheet, row.range)]
                          .filter(Boolean)
                          .join(' · ')
                      : t('appQueriesConnectionOnly')}
                  </dd>
                  {!row.connection && (
                    <dd className="qp-note">{t('appQueriesNoRefresh')}</dd>
                  )}
                </dl>
              )}
            </div>
          )
        })}
      </div>
    </aside>
  )
}

function Preview({ cells }: { readonly cells: string[][] }): React.JSX.Element {
  return (
    <div className="qp-preview">
      <table>
        <tbody>
          {cells.map((row, index) => (
            <tr key={index} className={index === 0 ? 'head' : undefined}>
              {row.map((cell, column) => (
                <td key={column} title={cell}>
                  {cell}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}
