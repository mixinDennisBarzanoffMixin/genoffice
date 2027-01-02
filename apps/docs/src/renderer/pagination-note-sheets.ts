// The sheets Page Preview adds for a footnote longer than its page are pages of
// their own: this numbers every sheet with them counted in.
import type { SectionInfo } from '@genoffice/docx-engine'
import { formatPageNumber, hfVariantOf, hfVariantReservedPx, type HfVariant } from './pagination-hf'
import { pageNoAfterOf, sectionFirstPages } from './pagination-slices'
import {
  footnoteContinuationChunks,
  type FootnoteChunk,
  type NoteLineEnd,
} from './pagination-measure'
import type { PageSlice, SectionGeom, SectionHfHeights } from './pagination-types'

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

export function noteSheets(
  slices: NoteSlice[],
  opts: {
    sections: SectionInfo[]
    geoms: SectionGeom[]
    heights: SectionHfHeights[]
    titlePg: (section: number) => boolean | undefined
    evenOddHf: boolean
    /** what the page's footnote area needs; null when it cannot continue (none, or in columns) */
    area: (
      index: number,
    ) => { height: number; avail: number; sepH: number; ends: NoteLineEnd[] } | null
    /** room for note text and separator on a continuation sheet with these strip heights */
    room: (index: number, headerPx: number, footerPx: number) => number
  },
): NoteSheet[] {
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
    const area = dropped ? null : opts.area(i)
    const chunks =
      area &&
      footnoteContinuationChunks(area.height, area.avail, area.sepH, area.ends, (k) => {
        const next = page(i, own.pageNo + k, false)
        return opts.room(i, next.headerPx, next.footerPx)
      })
    const more = (chunks ?? []).slice(1).map((_, k) => page(i, own.pageNo + k + 1, false))
    const long = !!area && area.height > area.avail + 1
    sheets.push({ ...own, long, ordinal: count + 1, dropped, chunks, more })
    if (dropped) return
    count += 1 + more.length
    last = { pageNo: own.pageNo + more.length, section: slice.section }
    grown ||= more.length > 0
  }

  slices.forEach((_, i) => add(i))
  return sheets
}
