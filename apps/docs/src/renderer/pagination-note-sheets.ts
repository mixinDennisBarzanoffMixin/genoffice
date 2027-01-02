// The sheets Page Preview adds for a footnote longer than its page are pages of
// their own: this numbers every sheet with them counted in.
import type { SectionInfo } from '@genoffice/docx-engine'
import { formatPageNumber, hfVariantOf, hfVariantReservedPx } from './pagination-hf'
import {
  footnoteContinuationChunks,
  type FootnoteChunk,
  type NoteLineEnd,
} from './pagination-measure'
import type { HfVariant, PageSlice, SectionHfHeights } from './pagination-types'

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
  /** continuation sheets inserted before this page */
  before: number
  chunks: FootnoteChunk[] | null
  /** one per continuation sheet, in order */
  more: NotePage[]
}

export function noteSheets(
  slices: Array<
    PageSlice & {
      pageNo: number
      display: string
      hf: { variant: HfVariant; headerPx: number; footerPx: number }
    }
  >,
  opts: {
    sections: SectionInfo[]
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
  let before = 0
  // what the continuation sheets so far add to the slicer's page numbers
  let shift = 0
  return slices.map((slice, i) => {
    const section = opts.sections[Math.min(slice.section, opts.sections.length - 1)]
    const opens = i === 0 || slices[i - 1].section !== slice.section
    if (opens && section?.pageNumberStart !== undefined) shift = 0
    const format = section?.pageNumberFmt
    // what the slicer put ahead of the number (chapter numbering)
    const prefix = slice.display.slice(
      0,
      slice.display.length - formatPageNumber(slice.pageNo, format).length,
    )
    const heights = opts.heights[Math.min(slice.section, opts.heights.length - 1)]
    const page = (pageNo: number, first: boolean): NotePage => {
      if (pageNo === slice.pageNo && first === opens)
        return { pageNo, display: slice.display, ...slice.hf }
      const variant = hfVariantOf(opts.titlePg(slice.section), first, opts.evenOddHf, pageNo)
      return {
        pageNo,
        display: prefix + formatPageNumber(pageNo, format),
        variant,
        ...hfVariantReservedPx(heights, variant),
      }
    }
    const own = page(slice.pageNo + shift, opens)
    const area = opts.area(i)
    const chunks =
      area &&
      footnoteContinuationChunks(area.height, area.avail, area.sepH, area.ends, (k) => {
        const next = page(own.pageNo + k, false)
        return opts.room(i, next.headerPx, next.footerPx)
      })
    const more = (chunks ?? []).slice(1).map((_, k) => page(own.pageNo + k + 1, false))
    const long = !!area && area.height > area.avail + 1
    const sheet = { ...own, long, before, chunks, more }
    before += more.length
    shift += more.length
    return sheet
  })
}
