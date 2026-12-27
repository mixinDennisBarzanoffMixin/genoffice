/**
 * One query of the Queries & Connections pane: what it is, where it loads, this
 * session's refresh state and, while selected, what can be done with it.
 */
import {
  ArrowSync16Regular,
  Database16Regular,
  DocumentTable16Regular,
  Globe16Regular,
  PlugConnected16Regular,
  TableLightning16Regular,
} from '@fluentui/react-icons'
import { dataRows } from '@genoffice/xlsx-gateway/gateway/xlsx-connections'

import type { ProjectSources, WorkbookConnection } from '../shared/desktop-api'
import { useI18n } from './i18n/locale'
import type { Query, QueryFailure, QueryState } from './queries-store'
import { qualifiedRange } from './query-place'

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
  return /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(sheet)
    ? `${sheet}!${range}`
    : qualifiedRange(sheet, range)
}

/** Why a refresh or a load failed, in the pane's words; null when it did not. */
export function failureText(
  t: ReturnType<typeof useI18n>['t'],
  state: QueryState,
  source: string | undefined,
): string | null {
  if (state.phase !== 'failed') return null
  if (state.reason === 'data') return state.message ? state.message : null
  return t(FAILURE_KEY[state.reason], { host: host(source), status: state.status ?? '' })
}

export interface QueryEntry {
  readonly id: string
  readonly index: number
  readonly query: Query
  readonly connection: WorkbookConnection | undefined
  readonly state: QueryState
  readonly range: string | undefined
  readonly found: string | null
}

export type QuerySection = 'preview' | 'details' | 'delete' | null

export function QueryRow({
  row,
  active,
  section,
  readonly,
  sources,
  connected,
  onSelect,
  setSection,
  onGo,
  onRefresh,
  onTie,
  onDelete,
  onRead,
}: {
  readonly row: QueryEntry
  readonly active: boolean
  readonly section: QuerySection
  readonly readonly: boolean
  readonly sources: ProjectSources
  /// The project has data connections this person may use.
  readonly connected: boolean
  readonly onSelect: () => void
  readonly setSection: (section: QuerySection) => void
  readonly onGo: (ref: string) => void
  readonly onRefresh: () => void
  readonly onTie: () => void
  readonly onDelete: () => void
  readonly onRead: (sheet: string, range: string, rows: number, columns: number) => string[][]
}): React.JSX.Element {
  const { t } = useI18n()
  const Icon = KIND_ICON[row.query.kind]
  const reason = failureText(
    t,
    row.state,
    row.connection?.kind === 'web' ? row.connection.source : undefined,
  )
  const destination = row.query.destination

  const meta = (): string => {
    const destination = row.query.destination
    if (!destination || !row.range) return t('appQueriesConnectionOnly')
    const count =
      row.found === null
        ? destination.rows
        : dataRows(row.found, destination.headerRows, destination.totalsRows)
    const parts = [
      place(destination.sheet, row.range),
      count === 0
        ? t('appQueriesNotLoaded')
        : t(count === 1 ? 'appQueriesRow' : 'appQueriesRows', { rows: count }),
    ]
    if (row.state.phase === 'done') {
      const time = new Date(row.state.at).toLocaleTimeString(undefined, {
        hour: '2-digit',
        minute: '2-digit',
      })
      parts.push(t('appQueriesRefreshedAt', { time }))
      if (row.state.dropped > 0)
        parts.push(t('appQueriesColumnsLeft', { count: row.state.dropped }))
      if (row.state.truncated) parts.push(t('appQueriesTruncated', { count: row.state.rows }))
    }
    // wraps between the parts, never inside one
    return parts.map((part) => part.replaceAll(' ', '\u00a0')).join(' · ')
  }

  /// `Sales database · public.orders`, for a query of the project's data.
  const origin = (connection: WorkbookConnection): string => {
    if (connection.kind === 'web') return connection.source
    const name = sources?.find((item) => item.source === connection.data.source)?.name
    const table = connection.data.table
    return [name, table ? `${table.schema}.${table.table}` : undefined].filter(Boolean).join(' · ')
  }

  return (
    <div className={`qp-item${active ? ' selected' : ''}`}>
      <div
        className="qp-row"
        role="option"
        aria-selected={active}
        tabIndex={0}
        onClick={() => {
          onSelect()
          if (destination && row.range) onGo(qualifiedRange(destination.sheet, row.range))
        }}
        onKeyDown={(event) => {
          if (event.key !== 'Enter' && event.key !== ' ') return
          event.preventDefault()
          onSelect()
          if (destination && row.range) onGo(qualifiedRange(destination.sheet, row.range))
        }}
      >
        <span
          className={`qp-kind qp-kind-${row.query.kind}`}
          data-tip={t(KIND_KEY[row.query.kind])}
        >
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
            <span className="qp-meta" title={meta()}>
              {meta()}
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
              onRefresh()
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
            <button type="button" className="qp-link" onClick={onTie}>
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
              onDelete()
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
                title={
                  row.connection?.kind === 'project' ? origin(row.connection) : row.query.source
                }
              >
                {row.connection?.kind === 'project' ? origin(row.connection) : row.query.source}
              </dd>
            </>
          )}
          <dt>{t('appQueriesLoadsTo')}</dt>
          <dd>
            {destination && row.range
              ? [destination.table, place(destination.sheet, row.range)].filter(Boolean).join(' · ')
              : t('appQueriesConnectionOnly')}
          </dd>
          {!row.connection && <dd className="qp-note">{t('appQueriesNoRefresh')}</dd>}
        </dl>
      )}
    </div>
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
