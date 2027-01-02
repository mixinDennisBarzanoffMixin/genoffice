import {
  shiftCellArea,
  shiftFormula,
  type StructuralOp,
} from '@genoffice/xlsx-gateway/gateway/xlsx-structure'

/** Where the formulas of the file are, and what they say, after a save that inserts, deletes or moves rows or columns. */
export function movedFormulas(ops: readonly { sheet: string; op: StructuralOp }[]) {
  const sheets = new Map<string, StructuralOp[]>()
  for (const { sheet, op } of ops) {
    const list = sheets.get(sheet) || []
    sheets.set(sheet, list)
    list.push(op)
  }
  return {
    any: sheets.size > 0,
    /** Null when the formula's own cell is deleted. */
    move<T extends { sheet: string; row: number; column: number; formula: string }>(
      cell: T,
    ): T | null {
      const { sheet, row, column } = cell
      const area = shiftCellArea(
        { startRow: row, endRow: row, startColumn: column, endColumn: column },
        sheets.get(sheet) || [],
      )
      if (area === null) return null
      const formula = [...sheets].reduce(
        (text, [edited, list]) => shiftFormula(text, sheet, edited, list),
        cell.formula,
      )
      return { ...cell, row: area.startRow, column: area.startColumn, formula }
    },
  }
}
