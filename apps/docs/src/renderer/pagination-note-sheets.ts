// The sheets Page Preview adds for a footnote longer than its page are pages of
// their own: this numbers every sheet with them counted in, for the preview's
// sheets and for the editor's pages.
import type { SectionInfo, SectionSettings } from '@genoffice/docx-engine'
import { noteSeparatorPx } from './line-metrics'
import { noteAreaPx } from './note-columns'
import { formatPageNumber, hfVariantOf, hfVariantReservedPx, type HfVariant } from './pagination-hf'
import {
  pageNoAfterOf,
  sectionFirstPages,
  sectionPageCounts,
  visiblePageCount,
} from './pagination-slices'
import {
  footnoteContinuationChunks,
  type FootnoteChunk,
  type NoteLineEnd,
} from './pagination-measure'
import { effectiveBottomPx, effectiveTopPx, sectionPageBox } from './pagination-sections'
import type { PageNoteItem, PageSlice, SectionGeom, SectionHfHeights } from './pagination-types'

export type NotePage = {
  pageNo: number
  display: string
  variant: HfVariant
  headerPx: number
  footerPx: number
}

export type NoteSheet = NotePage & {
  /** the footnote area runs past this page */
  long: boolean
  /** 1-based place of this page among all sheets */
  ordinal: number
  /** an odd/even parity blank the continuation sheets made needless */
  dropped: boolean
  chunks: FootnoteChunk[] | null
  /** the sheets after this one, in order: one per further chunk, then a parity
   *  blank when the continuation sheets made one necessary */
  more: NotePage[]
}

type NoteSlice = PageSlice & {
  pageNo: number
  display: string
  hf: { variant: HfVariant; headerPx: number; footerPx: number }
}

type NoteOptions = {
  sections: SectionInfo[]
  geoms: SectionGeom[]
  heights: SectionHfHeights[]
  titlePg: (section: number) => boolean | undefined
  evenOddHf: boolean
  settings: (slice: PageSlice) => SectionSettings
  /** footnotes of each page */
  notes: PageNoteItem[][]
  /** where the drawn lines of a page's over-long footnote area end */
  ends: (index: number) => NoteLineEnd[]
}

export function noteSheets(slices: NoteSlice[], opts: NoteOptions): NoteSheet[] {
  /** body height of page `i` with these strip heights */
  const room = (i: number, headerPx: number, footerPx: number) => {
    const s = opts.settings(slices[i])
    return sectionPageBox(s).height - effectiveTopPx(s, headerPx) - effectiveBottomPx(s, footerPx)
  }
  /** what the page's footnote area needs, when it runs past the page; columns cannot continue */
  const overflow = (i: number) => {
    const notes = opts.notes[i]
    if (!notes?.length || notes[0].cols) return null
    const slice = slices[i]
    const content = room(i, slice.hf.headerPx, slice.hf.footerPx)
    const sepH = noteSeparatorPx('footnote')
    const height = noteAreaPx(notes, null) + sepH
    const avail = Math.max(
      sepH + 18,
      content -
        (slice.repeatHeader?.height ?? 0) -
        Math.min(Math.max(0, slice.end - slice.start), content),
    )
    return height > avail + 1 ? { height, avail, sepH } : null
  }
  const firsts = sectionFirstPages(slices)
  const geomOf = (s: number) => opts.geoms[Math.min(s, opts.geoms.length - 1)]
  const sheets: NoteSheet[] = []
  // sheets drawn so far, and the number and section of the last one
  let count = 0
  let last = { pageNo: 0, section: -1 }
  // until a long footnote adds a sheet, the slicer's parity blanks stand
  let grown = false

  /** the page numbered `pageNo` that draws the strips of slice `i`'s section */
  const page = (i: number, pageNo: number, first: boolean): NotePage => {
    const slice = slices[i]
    if (pageNo === slice.pageNo && first === firsts[i])
      return { pageNo, display: slice.display, ...slice.hf }
    const format = opts.sections[Math.min(slice.section, opts.sections.length - 1)]?.pageNumberFmt
    // what the slicer put ahead of the number (chapter numbering)
    const prefix = slice.display.slice(
      0,
      slice.display.length - formatPageNumber(slice.pageNo, format).length,
    )
    const variant = hfVariantOf(opts.titlePg(slice.section), first, opts.evenOddHf, pageNo)
    return {
      pageNo,
      display: prefix + formatPageNumber(pageNo, format),
      variant,
      ...hfVariantReservedPx(
        opts.heights[Math.min(slice.section, opts.heights.length - 1)],
        variant,
      ),
    }
  }

  /** the parity an odd/even-page section asks of the sheet it opens on (1 odd, 0 even) */
  const wanted = (section: number) => {
    const g = geomOf(section)
    const parity =
      g?.startType === 'evenPage' || g?.startType === 'oddPage' ? g.startType : g?.numberingParity
    return parity === 'oddPage' ? 1 : parity === 'evenPage' ? 0 : null
  }

  const add = (i: number) => {
    const slice = slices[i]
    const next = slices[i + 1]
    // the slicer's parity blank: an empty page ahead of an odd/even-page section
    const blank =
      !!next &&
      slice.end === slice.start &&
      next.section !== slice.section &&
      wanted(next.section) !== null
    const dropped = grown && blank && (count + 1) % 2 === wanted(next.section)
    const opens = last.section !== slice.section
    const parity = wanted(slice.section)
    if (grown && opens && parity !== null && (count + 1) % 2 !== parity && !dropped) {
      // a blank the slicer had no reason for: it belongs to the section before
      const empty = page(i - 1, last.pageNo + 1, false)
      sheets[i - 1].more.push(empty)
      count += 1
      last = { ...last, pageNo: empty.pageNo }
    }
    const own = page(i, pageNoAfterOf(geomOf, last.pageNo, last.section, slice.section), firsts[i])
    const area = dropped ? null : overflow(i)
    const chunks =
      area &&
      footnoteContinuationChunks(area.height, area.avail, area.sepH, opts.ends(i), (k) => {
        const next = page(i, own.pageNo + k, false)
        return room(i, next.headerPx, next.footerPx)
      })
    const more = (chunks ?? []).slice(1).map((_, k) => page(i, own.pageNo + k + 1, false))
    const long = !!area
    sheets.push({ ...own, long, ordinal: count + 1, dropped, chunks, more })
    if (dropped) return
    count += 1 + more.length
    last = { pageNo: own.pageNo + more.length, section: slice.section }
    grown ||= more.length > 0
  }

  slices.forEach((_, i) => add(i))
  return sheets
}

/** page counts with the extra sheets in: the document's, and each page's section */
export function sheetTotals(slices: PageSlice[], sheets: NoteSheet[]) {
  /** what a slice's sheets add to the slicer's own page count */
  const added = sheets.map((sheet) => sheet.more.length - (sheet.dropped ? 1 : 0))
  return {
    total: added.reduce((n, count) => n + count, slices.length),
    sections: sectionPageCounts(slices).map((count, i) =>
      added.reduce((n, more, j) => (slices[j].section === slices[i].section ? n + more : n), count),
    ),
  }
}

/**
 * The editor's page counts. `numbers` is the printed number of each page the
 * canvas draws, in order. When a long footnote takes extra sheets, the cuts
 * take the numbers those sheets are printed with (in place, as the gap ledger
 * does), so page strips, fields and the contents table read them.
 */
export function editorPages(cuts: NoteSlice[], opts: NoteOptions) {
  const sheets = noteSheets(cuts, opts)
  /** the canvas draws a page for slice `i` (as visiblePageCount counts them) */
  const drawn = cuts.map((_, i) => visiblePageCount(cuts, i + 1) > visiblePageCount(cuts, i))
  if (!sheets.some((sheet) => sheet.more.length > 0))
    return {
      total: visiblePageCount(cuts),
      sections: sectionPageCounts(cuts),
      numbers: drawn.filter(Boolean).map((_, i) => i + 1),
      long: new Set<number>(),
    }
  sheets.forEach((sheet, i) => {
    if (sheet.dropped) return
    cuts[i].pageNo = sheet.pageNo
    cuts[i].display = sheet.display
    cuts[i].hf = { ...cuts[i].hf, variant: sheet.variant }
  })
  return {
    ...sheetTotals(cuts, sheets),
    /** pages whose footnote area takes sheets of their own */
    long: new Set(sheets.flatMap((sheet, i) => (sheet.more.length > 0 ? [i] : []))),
    // a blank the sheets dropped stands on the canvas for the sheet before it
    numbers: sheets.flatMap((sheet, i) =>
      drawn[i] ? [sheet.dropped ? sheet.ordinal - 1 : sheet.ordinal] : [],
    ),
  }
}
