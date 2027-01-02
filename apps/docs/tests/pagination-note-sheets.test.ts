import { describe, expect, it } from 'vitest'
import type { SectionInfo, SectionSettings } from '@genoffice/docx-engine'
import { editorPages, noteSheets } from '../src/renderer/pagination-note-sheets'
import type { SectionGeom } from '../src/renderer/pagination-types'

const slice = (pageNo: number, section = 0) => ({
  start: pageNo * 100,
  end: pageNo * 100 + 100,
  section,
  pageNo,
  display: `2-${pageNo}`,
  hf: { variant: 'default' as const, headerPx: 10, footerPx: 10 },
})

// a 75px page: 55px of body between default strips, 35px on an even page
const page = {
  pageWidth: 3000,
  pageHeight: 1125,
  marginTop: 0,
  marginBottom: 0,
  marginLeft: 0,
  marginRight: 0,
  headerDist: 0,
  footerDist: 0,
} as SectionSettings

/** the first page's area needs `added` continuation sheets */
const opts = (sections: object[], added = 2) => ({
  sections: sections as SectionInfo[],
  geoms: sections as SectionGeom[],
  heights: [{ headerPx: 10, footerPx: 10, evenHeaderPx: 30, evenFooterPx: 10 }],
  titlePg: () => false,
  evenOddHf: true,
  settings: () => page,
  notes: [[{ no: 1, id: '1', text: 'note', height: 50 }]],
  ends: () => [17, 34, 51].slice(0, added + 1).map((y) => ({ y, clean: true })),
})

describe('noteSheets', () => {
  it('counts continuation sheets into the numbers and variants that follow', () => {
    const sheets = noteSheets([slice(1), slice(2)], opts([{}]))
    expect(sheets[0].more.map((p) => [p.display, p.variant, p.headerPx])).toEqual([
      ['2-2', 'even', 30],
      ['2-3', 'default', 10],
    ])
    expect([sheets[1].pageNo, sheets[1].display, sheets[1].variant, sheets[1].ordinal]).toEqual([
      4,
      '2-4',
      'even',
      4,
    ])
  })

  it('keeps the number of a section that restarts', () => {
    const sheets = noteSheets([slice(1), slice(7, 1)], opts([{}, { pageNumberStart: 7 }]))
    expect([sheets[1].pageNo, sheets[1].display, sheets[1].ordinal]).toEqual([7, '2-7', 4])
  })

  it('keeps a continued section off its first-page strips', () => {
    const next = { ...slice(2, 1), continuedSection: true }
    const sheets = noteSheets([slice(1), next, slice(3, 1)], {
      ...opts([{}, {}]),
      titlePg: () => true,
    })
    expect(sheets[2].variant).not.toBe('first')
  })

  it('drops or adds the parity blank of an odd-page section as the added sheets ask', () => {
    const sections = [{}, { startType: 'oddPage' }]
    // the slicer's own blank, needless after one added sheet
    const blank = { ...slice(2), start: 300, end: 300 }
    const dropped = noteSheets([slice(1), blank, slice(3, 1)], opts(sections, 1))
    expect([dropped[1].dropped, dropped[2].pageNo, dropped[2].ordinal]).toEqual([true, 3, 3])
    // no blank from the slicer, and one added sheet makes it necessary
    const added = noteSheets([slice(1), slice(2), slice(3, 1)], opts(sections, 1))
    expect(added[1].more.map((p) => p.pageNo)).toEqual([4])
    expect([added[2].pageNo, added[2].ordinal]).toEqual([5, 5])
  })
})

describe('editorPages', () => {
  it('gives the cuts the numbers their sheets print, the extra ones counted', () => {
    const cuts = [slice(1), slice(2)]
    const pages = editorPages(cuts, opts([{}]))
    expect([pages.total, pages.numbers, pages.sections]).toEqual([4, [1, 4], [4, 4]])
    expect([cuts[1].pageNo, cuts[1].display, cuts[1].hf.variant]).toEqual([4, '2-4', 'even'])
  })

  it('gives a blank the sheets dropped the number of the page before it', () => {
    const blank = { ...slice(4), end: 400 }
    const cuts = [slice(1), slice(2), slice(3), blank, { ...slice(5, 1), start: 400 }]
    const pages = editorPages(cuts, opts([{}, { startType: 'oddPage' }], 1))
    expect([pages.total, pages.numbers]).toEqual([5, [1, 3, 4, 4, 5]])
  })

  it('leaves a document without a long footnote as it is', () => {
    const cuts = [slice(1), slice(2)]
    const pages = editorPages(cuts, { ...opts([{}]), notes: [] })
    expect([pages.total, pages.numbers]).toEqual([2, [1, 2]])
    expect(cuts).toEqual([slice(1), slice(2)])
  })
})
