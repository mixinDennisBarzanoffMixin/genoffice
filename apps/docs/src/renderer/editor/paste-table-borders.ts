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

/** eighths of a point; Word rounds a thin line up to 1pt in `border` and keeps the real one in `mso-border-alt` */
function eighths(el: HTMLElement, side: string): number {
  const css = el.getAttribute('style')!
  const real =
    new RegExp(`mso-border-${side}-alt:[^;]*?([\\d.]+)pt`, 'i').exec(css) ??
    /mso-border-alt:[^;]*?([\d.]+)pt/i.exec(css)
  if (real) return Number(real[1]) * 8
  const width = /^([\d.]+)(pt|px)$/.exec(el.style.getPropertyValue(`border-${side}-width`))
  return width ? Number(width[1]) * (width[2] === 'pt' ? 8 : 6) : HALF_POINT
}

function linesOf(el: HTMLElement): CellBorders | null {
  const lines: CellBorders = {}
  for (const side of SIDES) {
    const style = el.style.getPropertyValue(`border-${side}-style`)
    if (!style || style === 'none' || style === 'hidden') continue
    const szEighths = eighths(el, side)
    if (szEighths === 0) continue
    lines[side] = {
      style: STYLES[style] ?? 'single',
      szEighths,
      color: cssHex(el.style.getPropertyValue(`border-${side}-color`)) ?? 'auto',
    }
  }
  return Object.keys(lines).length > 0 ? lines : null
}

const saysNone = (el: HTMLElement): boolean =>
  SIDES.some((side) => el.style.getPropertyValue(`border-${side}-style`) !== '')

/** w:tcBorders of a cell another program wrote; our own copies draw theirs through the table */
export function pastedCellBorders(cell: HTMLElement): CellBorders | null {
  return cell.closest('table.doc-table') ? null : linesOf(cell)
}

/** w:tblBorders of a pasted table */
export function pastedTableBorders(table: HTMLElement): TableBorders {
  const cells = [...table.querySelectorAll<HTMLElement>('td, th')].filter(
    (cell) => cell.closest('table') === table,
  )
  const own = linesOf(table)
  if (own || cells.some(linesOf)) return { ...NO_LINES, ...own }
  const bare = table.getAttribute('border') === '0' || saysNone(table) || cells.some(saysNone)
  // a class can bring lines from a style sheet that is not pasted, as Excel's cells do
  return bare && !cells.some((cell) => cell.className) ? NO_LINES : WORD_TABLE_BORDERS
}
