/**
 * Picks what a query loads from the project: a data connection, then one of its
 * tables or saved queries, then (for a new query) where the rows go.
 */
import { useEffect, useState } from 'react'
import { ChevronLeft16Regular, Database16Regular, Table16Regular } from '@fluentui/react-icons'

import type { ProjectSources, ProjectTables } from '../shared/desktop-api'
import { useI18n } from './i18n/locale'
import type { ProjectTarget } from './project-queries'

export interface ProjectChoice {
  readonly name: string
  readonly data: ProjectTarget
  readonly newSheet: boolean
}

export function QueriesPicker({
  sources,
  tables,
  cell,
  onPick,
  onCancel,
}: {
  readonly sources: NonNullable<ProjectSources>
  readonly tables: (source: string) => Promise<ProjectTables>
  /// The selected cell, offered as a destination; absent when the choice needs none.
  readonly cell?: string
  /// An error message, or null when the choice was taken.
  readonly onPick: (choice: ProjectChoice) => Promise<string | null>
  readonly onCancel: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [source, setSource] = useState<string | null>(null)
  const [listing, setListing] = useState<ProjectTables | null>(null)
  const [search, setSearch] = useState('')
  const [chosen, setChosen] = useState<{
    readonly name: string
    readonly data: ProjectTarget
  } | null>(null)
  const [newSheet, setNewSheet] = useState(true)
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState<string | null>(null)

  useEffect(() => {
    if (source === null) return
    let alive = true
    tables(source).then(
      (found) => alive && setListing(found),
      (err: unknown) => alive && setError(err instanceof Error ? err.message : String(err)),
    )
    return () => {
      alive = false
    }
    // read once per chosen connection
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [source])

  const back = (): void => {
    setError(null)
    if (chosen) return setChosen(null)
    if (source === null) return onCancel()
    setSource(null)
    setListing(null)
    setSearch('')
  }

  const load = (): void => {
    if (!chosen) return
    setBusy(true)
    setError(null)
    void onPick({ ...chosen, newSheet })
      .then(setError, (err: unknown) => setError(err instanceof Error ? err.message : String(err)))
      .finally(() => setBusy(false))
  }

  const match = (name: string): boolean => name.toLowerCase().includes(search.trim().toLowerCase())
  const items =
    source === null || !listing
      ? []
      : [
          ...listing.datasets.map((item) => ({
            key: `d:${item.dataset}`,
            label: item.name,
            saved: true,
            name: item.name,
            data: { source, dataset: item.dataset },
          })),
          ...listing.tables.map((item) => ({
            key: `t:${item.schema}.${item.table}`,
            label: `${item.schema}.${item.table}`,
            saved: false,
            name: item.table,
            data: { source, table: item },
          })),
        ].filter((item) => match(item.label))
  const title = chosen
    ? chosen.name
    : source === null
      ? t('appQueriesChooseConnection')
      : t('appQueriesChooseTable')

  return (
    <div className="qp-picker" role="group" aria-label={title}>
      <div className="qp-picker-head">
        <button
          type="button"
          className="qp-icon-button"
          aria-label={t('appQueriesBack')}
          onClick={back}
        >
          <ChevronLeft16Regular />
        </button>
        <span className="qp-title" title={title}>
          {title}
        </span>
      </div>
      {source === null && (
        <div className="qp-options">
          {sources.map((item) => (
            <button
              key={item.source}
              type="button"
              className="qp-option"
              onClick={() => setSource(item.source)}
            >
              <Database16Regular />
              <span title={item.name}>{item.name}</span>
            </button>
          ))}
        </div>
      )}
      {source !== null && !chosen && (
        <>
          <input
            className="qp-search"
            type="search"
            aria-label={t('appQueriesSearch')}
            placeholder={t('appQueriesSearch')}
            value={search}
            onChange={(event) => setSearch(event.target.value)}
          />
          {!listing && !error && <p className="qp-empty">{t('appQueriesLoading')}</p>}
          <div className="qp-options">
            {items.map((item) => (
              <button
                key={item.key}
                type="button"
                className="qp-option"
                onClick={() => setChosen({ name: item.name, data: item.data })}
              >
                {item.saved ? <Database16Regular /> : <Table16Regular />}
                <span title={item.label}>{item.label}</span>
              </button>
            ))}
          </div>
        </>
      )}
      {chosen && (
        <div className="qp-load">
          {cell !== undefined && (
            <>
              <label>
                <input type="radio" checked={newSheet} onChange={() => setNewSheet(true)} />
                {t('appQueriesNewSheet')}
              </label>
              <label>
                <input type="radio" checked={!newSheet} onChange={() => setNewSheet(false)} />
                {t('appQueriesSelectedCell', { cell })}
              </label>
            </>
          )}
          <button type="button" className="qp-button qp-primary" disabled={busy} onClick={load}>
            {busy ? t('appQueriesLoading') : t('appQueriesLoad')}
          </button>
        </div>
      )}
      {error && (
        <p className="qp-empty qp-error" role="alert">
          {error}
        </p>
      )}
    </div>
  )
}
