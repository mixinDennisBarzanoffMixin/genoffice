/**
 * The lines of a table that came in as HTML. Word keeps the lines each cell
 * states, and draws none on a table that says it has none. A table that says
 * nothing (Markdown, a style sheet that stayed behind) gets the grid saving
 * writes, so that it looks the same before and after it is opened again.
 */
import type { CellBorder, CellBorders, TableBorders } from '@genoffice/docx-engine'
import { cssHex } from './css-hex'
import { WORD_TABLE_BORDERS } from './new-table'

const SIDES = ['top', 'left', 'bottom', 'right'] as const

const NONE: CellBorder = { style: 'none' }
const NO_LINES: TableBorders = {
  top: NONE,
  left: NONE,
  bottom: NONE,
  right: NONE,
  insideH: NONE,
  insideV: NONE,
}
const STYLES: Record<string, string> = { dashed: 'dashed', dotted: 'dotted', double: 'double' }
const HALF_POINT = 4
const NUMBER = '(\\d+(?:\\.\\d+)?|\\.\\d+)'

/** a width in whole eighths of a point, as the file counts them */
function eighthsOf(width: string): number {
  const found = new RegExp(`^${NUMBER}(pt|px)$`).exec(width)
  return found ? Math.round(Number(found[1]) * (found[2] === 'pt' ? 8 : 6)) : HALF_POINT
}

/** Word rounds a thin line up to 1pt in `border` and keeps the real one in `mso-border-alt` */
function eighths(el: HTMLElement, side: string): number {
  const css = el.getAttribute('style')!
  const stated = eighthsOf(el.style.getPropertyValue(`border-${side}-width`))
  if (stated > 8) return stated
  const real =
    new RegExp(`mso-border-${side}-alt:[^;]*?${NUMBER}pt`, 'i').exec(css) ??
    new RegExp(`mso-border-alt:[^;]*?${NUMBER}pt`, 'i').exec(css)
  return real ? eighthsOf(`${real[1]}pt`) : stated
}

const isOwn = (el: HTMLElement): boolean => el.closest('table.doc-table') !== null

/** a line as this editor draws it: Word's half-point one is a pixel wide, the automatic colour black */
function drawnLine(width: string, style: string, color: string): CellBorder {
  if (style === 'none') return NONE
  const hex = cssHex(color)
  return {
    style: STYLES[style] ?? 'single',
    szEighths: width === '1px' ? HALF_POINT : eighthsOf(width),
    color: hex && hex !== '000000' ? hex : 'auto',
  }
}

/** a side of a table of this editor (tableBordersCss) */
function tableLine(table: HTMLElement, side: string): CellBorder {
  const [width, style = 'none', color = ''] = table.style
    .getPropertyValue(`--doc-b-${side}`)
    .trim()
    .split(' ')
  return drawnLine(width!, style, color)
}

function linesOf(el: HTMLElement): CellBorders | null {
  const own = isOwn(el)
  const lines: CellBorders = {}
  for (const side of SIDES) {
    const read = (part: string) => el.style.getPropertyValue(`border-${side}-${part}`)
    const style = read('style')
    if (!style) continue
    if (own) {
      lines[side] = drawnLine(read('width'), style, read('color'))
      continue
    }
    if (style === 'none' || style === 'hidden') continue
    const szEighths = eighths(el, side)
    if (szEighths === 0) continue
    lines[side] = {
      style: STYLES[style] ?? 'single',
      szEighths,
      color: cssHex(read('color')) ?? 'auto',
    }
  }
  return Object.keys(lines).length > 0 ? lines : null
}

const saysNone = (el: HTMLElement): boolean =>
  SIDES.some((side) => el.style.getPropertyValue(`border-${side}-style`) !== '')

/** w:tcBorders of a pasted cell */
export const pastedCellBorders = linesOf

/** w:tblBorders of a pasted table */
export function pastedTableBorders(table: HTMLElement): TableBorders {
  if (isOwn(table))
    return {
      top: tableLine(table, 't'),
      left: tableLine(table, 'l'),
      bottom: tableLine(table, 'b'),
      right: tableLine(table, 'r'),
      insideH: tableLine(table, 'h'),
      insideV: tableLine(table, 'v'),
    }
  const cells = [...table.querySelectorAll<HTMLElement>('td, th')].filter(
    (cell) => cell.closest('table') === table,
  )
  const own = linesOf(table)
  if (own || cells.some(linesOf)) return { ...NO_LINES, ...own }
  const bare = table.getAttribute('border') === '0' || saysNone(table) || cells.some(saysNone)
  // a class can bring lines from a style sheet that is not pasted, as Excel's cells do
  return bare && !cells.some((cell) => cell.className) ? NO_LINES : WORD_TABLE_BORDERS
}
