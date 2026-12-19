import { CellValueType, ObjectMatrix, type Univer } from '@univerjs/core'
import {
  ErrorType,
  ErrorValueObject,
  FormulaDataModel,
  IDependencyManagerService,
  IFormulaRuntimeService,
  type FunctionVariantType,
} from '@univerjs/engine-formula'
import { INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/sheets'

import { formulaPriority } from './formula-display-priority'

function cycles(edges: ReadonlyMap<number, ReadonlySet<number>>): Set<number> {
  const reverse = new Map<number, number[]>()
  for (const id of edges.keys()) reverse.set(id, [])
  for (const [id, links] of edges) {
    for (const link of links) reverse.get(link)?.push(id)
  }

  const order: number[] = []
  const visited = new Set<number>()
  for (const root of edges.keys()) {
    const stack = [{ id: root, finished: false }]
    for (let node = stack.pop(); node; node = stack.pop()) {
      if (node.finished) {
        order.push(node.id)
        continue
      }
      const links = edges.get(node.id)
      if (!links || visited.has(node.id)) continue
      visited.add(node.id)
      stack.push({ id: node.id, finished: true })
      for (const id of links) stack.push({ id, finished: false })
    }
  }

  const cyclic = new Set<number>()
  visited.clear()
  for (const root of order.reverse()) {
    const group: number[] = []
    const stack = [root]
    for (let id = stack.pop(); id !== undefined; id = stack.pop()) {
      if (visited.has(id)) continue
      visited.add(id)
      group.push(id)
      const links = reverse.get(id)
      if (links) for (const link of links) stack.push(link)
    }
    if (group.length > 1 || (group.length === 1 && edges.get(root)?.has(root))) {
      for (const id of group) cyclic.add(id)
    }
  }
  return cyclic
}

function dependencies(model: FormulaDataModel, graph: IDependencyManagerService) {
  const edges = new Map<number, Set<number>>()
  for (const [unitId, sheets] of Object.entries(model.getFormulaData())) {
    if (!sheets) continue
    for (const [sheetId, rows] of Object.entries(sheets)) {
      if (!rows) continue
      new ObjectMatrix(rows).forValue((row, col, formula) => {
        if (!formula) return
        const id = graph.getFormulaDependency(unitId, sheetId, row, col)
        if (typeof id !== 'number') return
        const range = { startRow: row, endRow: row, startColumn: col, endColumn: col }
        edges.set(id, graph.searchDependency([{ unitId, sheetId, range }]))
      })
    }
  }
  return edges
}

type Cell = { unit: string; sheet: string; row: number; col: number; formula: string | undefined }

function address(unit: string, sheet: string, row: number, column: number) {
  return JSON.stringify([unit, sheet, row, column])
}

export function installFormulaCycles(univer: Univer) {
  const injector = univer.__getInjector()
  const engine = injector.get(IFormulaRuntimeService)
  const graph = injector.get(IDependencyManagerService)
  const model = injector.get(FormulaDataModel)
  const enable = engine.enableCycleDependency.bind(engine)
  const shown = new Map<string, Cell>()
  const retained = new Map<string, Cell>()
  let cyclic = new Set<number>()

  // Univer calculates one iteration when it finds a cycle. Use its dependency
  // index to identify the participating cells before those values are written.
  engine.enableCycleDependency = () => {
    enable()
    cyclic = cycles(dependencies(model, graph))
  }
  function resolve(value: FunctionVariantType): FunctionVariantType {
    const cycle = engine.isCycleDependency()
    if (!cycle && !shown.size && !retained.size) return value
    const unit = engine.currentUnitId
    const sheet = engine.currentSubUnitId
    const row = engine.currentRow
    const col = engine.currentColumn
    const key = address(unit, sheet, row, col)
    retained.delete(key)
    if (cycle) {
      const id = graph.getFormulaDependency(unit, sheet, row, col)
      if (typeof id === 'number' && cyclic.has(id)) {
        const formula = model.getFormulaData()[unit]?.[sheet]?.[row]?.[col]?.f
        shown.set(key, { unit, sheet, row, col, formula })
        return ErrorValueObject.create(ErrorType.CYCLE)
      }
    }
    shown.delete(key)
    return value
  }

  const display = injector.get(SheetInterceptorService).intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
    priority: formulaPriority.circularError,
    handler(cell, location, next) {
      const formula = location.rawData?.f
      if (!formula) return next(cell)
      const key = address(location.unitId, location.subUnitId, location.row, location.col)
      const cycle = cell?.v === ErrorType.CYCLE && shown.has(key)
      const pending = (cell?.v === undefined || cell.v === null) && retained.get(key)?.formula === formula
      return next(cycle || pending ? { ...cell, t: CellValueType.STRING, v: '#CIRC!' } : cell)
    },
  })
  return {
    resolve,
    snapshot(unit: string) {
      return [...retained.values(), ...shown.values()].filter((cell) => cell.unit === unit)
    },
    restore(unit: string, cells: readonly Cell[] = []) {
      shown.clear()
      retained.clear()
      // Circular results have no XLSX cache. Keep the saved sheet's display
      // until the new runtime publishes results for the same formulas.
      for (const cell of cells) {
        if (cell.formula !== undefined) {
          retained.set(address(unit, cell.sheet, cell.row, cell.col), { ...cell, unit })
        }
      }
    },
    dispose() {
      display.dispose()
      engine.enableCycleDependency = enable
    },
  }
}
