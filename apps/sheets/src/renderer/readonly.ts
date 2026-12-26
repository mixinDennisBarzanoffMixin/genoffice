/** Fixed per-frame mode; disable execution without selecting an RPC worker. */
export function configuration(name: string, options: unknown, readonly: boolean): unknown {
  if (!readonly || !['UNIVER_ENGINE_FORMULA_PLUGIN', 'SHEET_PLUGIN', 'SHEETS_FORMULA_PLUGIN'].includes(name)) return options
  return {
    ...(typeof options === 'object' && options !== null ? options : {}),
    // On the Sheets plugins this flag selects remote execution and requires RPC.
    // Only the engine flag removes the interpreter and calculation service.
    notExecuteFormula: name === 'UNIVER_ENGINE_FORMULA_PLUGIN',
    // Pinned 0.25.1 CalculationMode.NO_CALCULATION; checked against the real enum.
    initialFormulaComputing: 2,
  }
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
