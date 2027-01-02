import { describe, expect, it, vi } from 'vitest'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import type { NoteInfo } from '@genoffice/docx-engine'
import { PageEndnotes, PageFootnotes } from '../src/renderer/components/PageNoteAreas'
import { endnotesAnchorY, footnoteContinuationChunks } from '../src/renderer/pagination'

function render(element: React.ReactElement): { container: HTMLElement; unmount: () => void } {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  act(() => root.render(element))
  return {
    container,
    unmount: () => {
      act(() => root.unmount())
      container.remove()
    },
  }
}

const note = (id: string, text: string): NoteInfo => ({ id, text })

describe('PageEndnotes — canvas endnote area (Word parity)', () => {
  it('renders no heading, roman superscript markers, and the entry text', () => {
    const { container, unmount } = render(
      createElement(PageEndnotes, {
        notes: [note('1', 'first'), note('2', 'second')],
        top: null,
        onEdit: () => {},
        onDelete: () => {},
      }),
    )
    // Word shows no "Endnotes" heading: the area starts at the numbered entries
    expect(container.querySelector('.page-notes-label')).toBeNull()
    const sups = Array.from(container.querySelectorAll('.page-note sup'), (s) => s.textContent)
    expect(sups).toEqual(['i', 'ii'])
    expect(container.textContent).toContain('first')
    unmount()
  })

  it('omits the numeral for notes without a self-reference mark run (Word probe: empty endnotes keep their line but show no number)', () => {
    const { container, unmount } = render(
      createElement(PageEndnotes, {
        notes: [{ id: '1', text: '', noRefMark: true }, note('2', 'second')],
        top: null,
        onEdit: () => {},
        onDelete: () => {},
      }),
    )
    const rows = Array.from(container.querySelectorAll('.page-note'))
    expect(rows).toHaveLength(2)
    expect(rows[0].querySelector('sup')).toBeNull()
    expect(rows[1].querySelector('sup')?.textContent).toBe('ii')
    unmount()
  })

  it('anchors at the measured flow end when a top is provided', () => {
    const { container, unmount } = render(
      createElement(PageEndnotes, {
        notes: [note('1', 'x')],
        top: 421.5,
        onEdit: () => {},
        onDelete: () => {},
      }),
    )
    const area = container.querySelector('.page-endnotes') as HTMLElement
    expect(area.classList.contains('page-endnotes-anchored')).toBe(true)
    expect(area.style.top).toBe('421.5px')
    unmount()
  })

  it('falls back to flow stacking before the first measure (no anchor class)', () => {
    const { container, unmount } = render(
      createElement(PageEndnotes, {
        notes: [note('1', 'x')],
        top: null,
        onEdit: () => {},
        onDelete: () => {},
      }),
    )
    const area = container.querySelector('.page-endnotes') as HTMLElement
    expect(area.classList.contains('page-endnotes-anchored')).toBe(false)
    expect(area.style.top).toBe('')
    unmount()
  })

  it('forwards edit/delete to the handlers', () => {
    const onEdit = vi.fn()
    const onDelete = vi.fn()
    const { container, unmount } = render(
      createElement(PageEndnotes, { notes: [note('7', 'x')], top: 10, onEdit, onDelete }),
    )
    const [edit, del] = Array.from(container.querySelectorAll<HTMLButtonElement>('.page-note-btn'))
    act(() => edit.click())
    act(() => del.click())
    expect(onEdit).toHaveBeenCalledWith('7')
    expect(onDelete).toHaveBeenCalledWith('7')
    unmount()
  })
})

describe('PageFootnotes — end-of-document footnote list', () => {
  it('skips entries already shown in page gaps but keeps full-list numbering', () => {
    const { container, unmount } = render(
      createElement(PageFootnotes, {
        notes: [note('a', 'one'), note('b', 'two'), note('c', 'three')],
        skipIds: new Set(['a', 'b']),
        onEdit: () => {},
        onDelete: () => {},
      }),
    )
    const sups = Array.from(container.querySelectorAll('.page-note sup'), (s) => s.textContent)
    expect(sups).toEqual(['3'])
    expect(container.textContent).toContain('three')
    unmount()
  })

  it('renders nothing when every entry lives in a page gap', () => {
    const { container, unmount } = render(
      createElement(PageFootnotes, {
        notes: [note('a', 'one')],
        skipIds: new Set(['a']),
        onEdit: () => {},
        onDelete: () => {},
      }),
    )
    expect(container.querySelector('.page-notes')).toBeNull()
    unmount()
  })

  it('anchors above the bottom margin when print-layout box geometry is supplied', () => {
    const { container, unmount } = render(
      createElement(PageFootnotes, {
        notes: [note('a', 'last page note')],
        skipIds: new Set<string>(),
        box: { left: 96, width: 600, bottom: 121 },
        onEdit: () => {},
        onDelete: () => {},
      }),
    )
    const el = container.querySelector('.page-notes') as HTMLElement
    expect(el.classList.contains('page-notes-anchored')).toBe(true)
    expect(el.style.left).toBe('96px')
    expect(el.style.width).toBe('600px')
    expect(el.style.bottom).toBe('121px')
    unmount()
  })

  it('cuts oversize footnote areas between lines of different heights', () => {
    const ends = [17, 34, 60, 77, 103, 120, 137].map((y) => ({ y, clean: true }))
    expect(footnoteContinuationChunks(120, 400, 16, ends, () => 930)).toBeNull()
    expect(footnoteContinuationChunks(153, 70, 16, [], () => 930)).toBeNull()
    expect(footnoteContinuationChunks(153, 70, 16, ends, () => 76)).toEqual([
      { offset: 0, height: 34 },
      { offset: 34, height: 43 },
      { offset: 77, height: 60 },
    ])
  })

  it('ends a chunk where no letters reach across, when that keeps half the space', () => {
    const ends = [17, 34, 51, 68].map((y) => ({ y, clean: y === 34 || y === 68 }))
    expect(footnoteContinuationChunks(84, 70, 16, ends, () => 70)![0].height).toBe(34)
    expect(footnoteContinuationChunks(84, 30, 16, ends, () => 70)![0].height).toBe(17)
  })

  it('gives a line taller than its page a chunk to itself', () => {
    expect(
      footnoteContinuationChunks(
        200,
        50,
        16,
        [17, 180].map((y) => ({ y, clean: true })),
        () => 60,
      ),
    ).toEqual([
      { offset: 0, height: 17 },
      { offset: 17, height: 163 },
    ])
  })
})

describe('endnotesAnchorY — flow-end anchor for the endnote area', () => {
  const child = (opts: { cls?: string; bottom: number; height: number }): HTMLElement => {
    const el = document.createElement('div')
    if (opts.cls) el.className = opts.cls
    el.getBoundingClientRect = () =>
      ({ bottom: opts.bottom, height: opts.height, top: opts.bottom - opts.height }) as DOMRect
    return el
  }

  it('anchors below the last visible block, in layout px', () => {
    const pm = document.createElement('div')
    pm.append(child({ bottom: 300, height: 20 }), child({ bottom: 500, height: 30 }))
    expect(endnotesAnchorY(pm, 100, 2)).toBe(200)
  })

  it('skips page gaps, float hosts and zero-height markers at the tail', () => {
    const pm = document.createElement('div')
    pm.append(
      child({ bottom: 500, height: 30 }),
      child({ bottom: 501, height: 0 }),
      child({ cls: 'page-gap', bottom: 900, height: 200 }),
      child({ cls: 'page-float-host', bottom: 910, height: 10 }),
    )
    expect(endnotesAnchorY(pm, 0, 1)).toBe(500)
  })

  it('returns null when no visible block exists', () => {
    const pm = document.createElement('div')
    pm.append(child({ bottom: 10, height: 0 }))
    expect(endnotesAnchorY(pm, 0, 1)).toBeNull()
  })
})

describe('note areas: engine numbering', () => {
  it('markers follow the supplied numbers (body order / numStart) instead of list position', () => {
    const { container, unmount } = render(
      createElement(PageFootnotes, {
        notes: [note('a', 'first'), note('b', 'second')],
        skipIds: new Set<string>(),
        numberOf: (n) => (n.id === 'a' ? 6 : 5),
        onEdit: () => {},
        onDelete: () => {},
      }),
    )
    const sups = Array.from(container.querySelectorAll('.page-note sup'), (s) => s.textContent)
    expect(sups).toEqual(['6', '5'])
    unmount()
  })
})

describe('note-area CSS contract (document data, not chrome)', () => {
  const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')
  const ruleOf = (selector: string): string => {
    const m = css.match(new RegExp(`${selector.replace(/[.[\]]/g, '\\$&')}\\s*\\{([^}]*)\\}`))
    expect(m, `rule ${selector} missing`).toBeTruthy()
    return m![1]
  }

  it('note-area markers inherit the area ink (no accent/link blue) and superscript', () => {
    const rule = ruleOf('.page-note sup')
    expect(rule).not.toContain('color')
    // flex rows ignore vertical-align: the raise comes from a relative offset
    expect(rule).toContain('position: relative')
    expect(rule).toMatch(/top:\s*-0\.\d+em/)
  })

  it('anchored endnote area is absolutely positioned (top set inline per measure)', () => {
    const rule = ruleOf('.page-endnotes-anchored')
    expect(rule).toContain('position: absolute')
  })

  it('the endnote heading style is gone with the heading itself', () => {
    expect(css).not.toContain('.page-notes-label')
  })
})
