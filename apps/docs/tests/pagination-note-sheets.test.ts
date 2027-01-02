import { describe, expect, it } from 'vitest'
import type { SectionInfo } from '@genoffice/docx-engine'
import { noteSheets } from '../src/renderer/pagination-note-sheets'
import type { SectionGeom } from '../src/renderer/pagination-types'

const slice = (pageNo: number, section = 0) => ({
  start: pageNo * 100,
  end: pageNo * 100 + 100,
  section,
  pageNo,
  display: `2-${pageNo}`,
  hf: { variant: 'default' as const, headerPx: 10, footerPx: 10 },
})

/** the first page's area needs `added` continuation sheets */
const opts = (sections: object[], added = 2) => ({
  sections: sections as SectionInfo[],
  geoms: sections as SectionGeom[],
  heights: [{ headerPx: 10, footerPx: 10, evenHeaderPx: 30, evenFooterPx: 10 }],
  titlePg: () => false,
  evenOddHf: true,
  area: (i: number) =>
    i === 0
      ? {
          height: 66,
          avail: 33,
          sepH: 16,
          ends: [17, 34, 51].slice(0, added + 1).map((y) => ({ y, clean: true })),
        }
      : null,
  room: () => 33,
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
