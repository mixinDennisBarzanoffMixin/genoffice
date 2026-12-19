import type { Univer } from '@univerjs/core'
import {
  ErrorType,
  ErrorValueObject,
  FormulaDataModel,
  IDependencyManagerService,
  IFormulaRuntimeService,
} from '@univerjs/engine-formula'
import { INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/sheets'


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
      for (const [row, cells] of Object.entries(rows)) {
        for (const [column, formula] of Object.entries(cells)) {
          if (!formula) continue
          const y = Number(row)
          const x = Number(column)
          const id = graph.getFormulaDependency(unitId, sheetId, y, x)
          if (id === undefined || id === null) continue
          const range = { startRow: y, endRow: y, startColumn: x, endColumn: x }
          edges.set(id, graph.searchDependency([{ unitId, sheetId, range }]))
        }
      }
    }
  }
  return edges
}

function address(unit: string, sheet: string, row: number, column: number) {
  return JSON.stringify([unit, sheet, row, column])
}

export function installFormulaCycles(univer: Univer): { dispose(): void } {
  const injector = univer.__getInjector()
  const engine = injector.get(IFormulaRuntimeService)
  const graph = injector.get(IDependencyManagerService)
  const model = injector.get(FormulaDataModel)
  const enable = engine.enableCycleDependency.bind(engine)
  const write = engine.setRuntimeData.bind(engine)
  const shown = new Set<string>()
  let cyclic = new Set<number>()

  // Univer calculates one iteration when it finds a cycle. Use its dependency
  // index to identify the participating cells before those values are written.
  engine.enableCycleDependency = () => {
    enable()
    cyclic = cycles(dependencies(model, graph))
  }
  engine.setRuntimeData = (value) => {
    const cycle = engine.isCycleDependency()
    if (!cycle && !shown.size) {
      write(value)
      return
    }
    const unit = engine.currentUnitId
    const sheet = engine.currentSubUnitId
    const row = engine.currentRow
    const col = engine.currentColumn
    const key = address(unit, sheet, row, col)
    if (cycle) {
      const id = graph.getFormulaDependency(unit, sheet, row, col)
      if (typeof id === 'number' && cyclic.has(id)) {
        shown.add(key)
        write(ErrorValueObject.create(ErrorType.CYCLE))
        return
      }
    }
    shown.delete(key)
    write(value)
  }

  const display = injector.get(SheetInterceptorService).intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
    // Show Formulas still takes precedence over cycle errors and cached values.
    priority: 9997.5,
    handler(cell, location, next) {
      if (cell?.v !== ErrorType.CYCLE || !location.rawData?.f) return next(cell)
      const key = address(location.unitId, location.subUnitId, location.row, location.col)
      return next(shown.has(key) ? { ...cell, v: '#CIRC!' } : cell)
    },
  })
  return {
    dispose() {
      display.dispose()
      engine.enableCycleDependency = enable
      engine.setRuntimeData = write
    },
  }
}
