import type { Plugin, PluginCtor } from '@univerjs/core'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { CalculationMode, UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'

/** Fixed for the life of a frame. A viewer keeps the saved results and never calculates them here. */
export type EditorMode = 'viewer' | 'editor'

/** One plugin's forced options, checked against what its registration takes. */
function forced<T extends PluginCtor<Plugin>>(plugin: T, options: NonNullable<ConstructorParameters<T>[0]>) {
  return [plugin.pluginName, options] as const
}

const viewer = new Map<string, object>([
  // Only the engine's flag removes the interpreter and the calculation service.
  forced(UniverFormulaEnginePlugin, { notExecuteFormula: true }),
  // On the Sheets plugins the same flag selects remote execution and requires RPC.
  forced(UniverSheetsPlugin, { notExecuteFormula: false }),
  forced(UniverSheetsFormulaPlugin, {
    notExecuteFormula: false,
    initialFormulaComputing: CalculationMode.NO_CALCULATION,
  }),
])

/** The options a plugin is registered with in this mode, without selecting an RPC worker. */
export function configuration(plugin: PluginCtor<Plugin>, options: object | undefined, mode: EditorMode) {
  const override = viewer.get(plugin.pluginName)
  if (mode === 'editor' || !override) return options
  return { ...options, ...override }
}

/** The connected toolbar dispatches only existing session-local view actions. */
export function viewing(command: string): boolean {
  if (['find', 'zoom-in', 'zoom-out', 'zoom-reset', 'zoom-to-selection'].includes(command)) return true
  if (!/^zoom:\d{2,3}$/.test(command)) return false
  const percent = Number(command.slice(5))
  return percent >= 50 && percent <= 400
}

/** Operations, plus the commands that move the selection or filter rows in this frame only: nothing is saved. */
export function navigation(id: string, operation: boolean): boolean {
  if (id === 'ui.operation.open-replace-dialog') return false
  return operation || [
    'sheet.command.set-zoom-ratio',
    'sheet.command.scroll-to-cell',
    'sheet.command.set-scroll-relative',
    'sheet.command.scroll-view',
    'sheet.command.scroll-view-reset',
    'sheet.command.move-selection',
    'sheet.command.move-selection-enter-tab',
    'sheet.command.expand-selection',
    'doc.command-replace-snapshot',
    // Excel's jumps: Ctrl+arrows, Home, Ctrl+Home/End and their Shift forms.
    'genoffice.command.move-selection-excel-jump',
    'genoffice.command.expand-selection-excel-jump',
    'genoffice.command.select-sheet-home',
    'genoffice.command.select-sheet-end',
    'genoffice.command.select-row-home',
    'genoffice.command.expand-row-home',
    'genoffice.command.expand-sheet-home',
    'genoffice.command.expand-sheet-end',
    'genoffice.command.select-whole-column',
    'genoffice.command.select-whole-row',
    'genoffice.command.select-current-region',
    'genoffice.command.activate-adjacent-sheet',
    // The file's own filter buttons; adding, moving or removing a filter stays refused.
    'sheet.command.set-filter-criteria',
    'sheet.command.clear-filter-criteria',
    'sheet.command.re-calc-filter',
    'sheet.mutation.set-filter-criteria',
    'sheet.mutation.re-calc-filter',
    'sheet.command.set-table-filter',
    'sheet.mutation.set-table-filter',
  ].includes(id)
}
