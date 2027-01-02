import { describe, expect, it } from 'vitest'
import type { SectionInfo } from '@genoffice/docx-engine'
import { noteSheets } from '../src/renderer/pagination-note-sheets'

const slice = (pageNo: number, section = 0) => ({
  start: pageNo * 100,
  end: pageNo * 100 + 100,
  section,
  pageNo,
  display: `2-${pageNo}`,
  hf: { variant: 'default' as const, headerPx: 10, footerPx: 10 },
})

/** the first page's area needs two continuation sheets */
const opts = (sections: SectionInfo[]) => ({
  sections,
  heights: [{ headerPx: 10, footerPx: 10, evenHeaderPx: 30, evenFooterPx: 10 }],
  titlePg: () => false,
  evenOddHf: true,
  area: (i: number) =>
    i === 0
      ? { height: 66, avail: 33, sepH: 16, ends: [17, 34, 51].map((y) => ({ y, clean: true })) }
      : null,
  room: () => 33,
})

describe('noteSheets', () => {
  it('counts continuation sheets into the numbers and variants that follow', () => {
    const sheets = noteSheets([slice(1), slice(2)], opts([{} as SectionInfo]))
    expect(sheets[0].more.map((p) => [p.display, p.variant, p.headerPx])).toEqual([
      ['2-2', 'even', 30],
      ['2-3', 'default', 10],
    ])
    expect([sheets[1].pageNo, sheets[1].display, sheets[1].variant, sheets[1].before]).toEqual([
      4,
      '2-4',
      'even',
      2,
    ])
  })

  it('keeps the number of a section that restarts', () => {
    const sections = [{}, { pageNumberStart: 7 }] as SectionInfo[]
    const sheets = noteSheets([slice(1), slice(7, 1)], opts(sections))
    expect([sheets[1].pageNo, sheets[1].display, sheets[1].before]).toEqual([7, '2-7', 2])
  })
})
