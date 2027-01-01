import type { NoteInfo } from '@genoffice/docx-engine'
import { noteMarkText } from '../note-format'
import { noteSeparatorPx, noteSeparatorRulePx } from '../line-metrics'
import { type CSSProperties, useEffect, useRef, useSyncExternalStore } from 'react'
import { useI18n } from '../i18n/locale'
import { docHyphenationSig, onDocHyphenationChange } from '../editor/hyphenation'
import {
  STATIC_HYPH_CLASS,
  enforceStaticLineRules,
  hyphenPieces,
} from '../editor/hyphenation-static'
import { HyphenatedText } from './HyphenatedText'

function NoteRow({
  kind,
  marker,
  note,
  editTip,
  deleteTip,
  onEdit,
  onDelete,
}: {
  kind: 'footnote' | 'endnote'
  marker: string
  note: NoteInfo
  editTip: string
  deleteTip: string
  onEdit: (id: string) => void
  onDelete: (id: string) => void
}) {
  const hyphenation = useSyncExternalStore(onDocHyphenationChange, docHyphenationSig)
  const pieces = hyphenPieces([note.text])
  const rowRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (hyphenation && rowRef.current) enforceStaticLineRules(rowRef.current)
  }, [hyphenation, note.text])
  return (
    <div
      ref={rowRef}
      className={hyphenation ? `page-note ${STATIC_HYPH_CLASS}` : 'page-note'}
      data-note-row={kind}
      data-note-id={note.id}
    >
      {!note.noRefMark && <sup>{marker}</sup>}
      <span className="page-note-text">
        {pieces ? <HyphenatedText pieces={pieces[0]} /> : note.text}
      </span>
      <button
        className="page-note-btn"
        data-tip={editTip}
        aria-label={editTip}
        onClick={() => onEdit(note.id)}
      >
        ✎
      </button>
      <button
        className="page-note-btn"
        data-tip={deleteTip}
        aria-label={deleteTip}
        onClick={() => onDelete(note.id)}
      >
        ×
      </button>
    </div>
  )
}

/** Positioned footnote area on the last page of print layout (layout px inside .page-wrap) */
export type FootnoteAreaBox = {
  bottom: number
  left: number
  width: number
  top?: number
}

/** End-of-document footnote list; entries already shown in canvas page gaps are skipped (numbering keeps full-list order) */
export function PageFootnotes({
  notes,
  skipIds,
  box,
  numberOf,
  fmtOf,
  onEdit,
  onDelete,
}: {
  notes: NoteInfo[]
  skipIds: ReadonlySet<string>
  /** anchored position on the last page in print layout; null/undefined flows after the editor */
  box?: FootnoteAreaBox | null
  /** display number of a note (document reference order); default = list position */
  numberOf?: (note: NoteInfo, index: number) => number
  /** w:numFmt of a note's section */
  fmtOf?: (note: NoteInfo) => string | undefined
  onEdit: (id: string) => void
  onDelete: (id: string) => void
}) {
  const { t } = useI18n()
  const shown = notes.filter((n) => !skipIds.has(n.id))
  if (shown.length === 0) return null
  const style: (CSSProperties & { '--note-sep-h': string; '--note-sep-rule': string }) | undefined =
    box
      ? {
          left: box.left,
          width: box.width,
          ...(box.top !== undefined ? { top: box.top } : { bottom: box.bottom }),
          '--note-sep-h': `${noteSeparatorPx('footnote')}px`,
          '--note-sep-rule': `${noteSeparatorRulePx('footnote')}px`,
        }
      : undefined
  return (
    <div
      className={box ? 'page-notes page-notes-anchored' : 'page-notes'}
      style={style}
    >
      {shown.map((n) => (
        <NoteRow
          key={`f${n.id}`}
          kind="footnote"
          marker={noteMarkText(
            'footnote',
            numberOf?.(n, notes.indexOf(n)) ?? notes.indexOf(n) + 1,
            fmtOf?.(n),
          )}
          note={n}
          editTip={t('appEditFootnote')}
          deleteTip={t('appDeleteFootnote')}
          onEdit={onEdit}
          onDelete={onDelete}
        />
      ))}
    </div>
  )
}

/**
 * Endnote area (lowerRoman unless w:endnotePr says otherwise), never mixed into the footnote block. Word shows
 * no heading and places it right after the last body line, so when the measured
 * flow-end anchor is available the area is absolutely positioned there instead
 * of stacking after the (page-tall) editor.
 */
export function PageEndnotes({
  notes,
  top,
  numberOf,
  fmtOf,
  onEdit,
  onDelete,
}: {
  notes: NoteInfo[]
  /** flow-end anchor (layout px from the page-wrap top); null = not measured yet */
  top: number | null
  numberOf?: (note: NoteInfo, index: number) => number
  fmtOf?: (note: NoteInfo) => string | undefined
  onEdit: (id: string) => void
  onDelete: (id: string) => void
}) {
  const { t } = useI18n()
  if (notes.length === 0) return null
  return (
    <div
      className={`page-notes page-endnotes${top != null ? ' page-endnotes-anchored' : ''}`}
      style={top != null ? { top } : undefined}
    >
      {notes.map((n, i) => (
        <NoteRow
          key={`e${n.id}`}
          kind="endnote"
          marker={noteMarkText('endnote', numberOf?.(n, i) ?? i + 1, fmtOf?.(n))}
          note={n}
          editTip={t('appEditEndnote')}
          deleteTip={t('appDeleteEndnote')}
          onEdit={onEdit}
          onDelete={onDelete}
        />
      ))}
    </div>
  )
}
