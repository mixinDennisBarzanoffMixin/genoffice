// @vitest-environment jsdom
/**
 * A throw inside the Ribbon (e.g. a selection probe hitting an invalid range)
 * must not unmount the spreadsheet editor or discard unsaved edits (#1814).
 */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'

import { RibbonErrorBoundary } from '../src/renderer/RibbonErrorBoundary'

let root: Root | null = null
let container: HTMLDivElement | null = null

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

afterEach(async () => {
  if (root) await act(async () => root?.unmount())
  container?.remove()
  root = null
  container = null
  vi.restoreAllMocks()
})

describe('RibbonErrorBoundary', () => {
  it('catches a Ribbon throw, keeps the editor sibling mounted, and recovers on Retry', async () => {
    vi.spyOn(console, 'error').mockImplementation(() => {})
    let fail = true
    function FlakyRibbon() {
      if (fail) throw new Error('Range is out of bounds')
      return createElement('div', { 'data-testid': 'ribbon-ok' }, 'Ribbon OK')
    }

    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
    await act(async () => {
      root?.render(
        createElement(
          'main',
          { className: 'app-shell' },
          createElement(RibbonErrorBoundary, {
            resetKey: 'Data',
            children: createElement(FlakyRibbon),
          }),
          createElement('div', { 'data-testid': 'grid' }, 'Unsaved grid'),
        ),
      )
    })

    expect(container.querySelector('[data-testid="grid"]')?.textContent).toBe('Unsaved grid')
    expect(container.querySelector('[role="alert"]')).not.toBeNull()

    fail = false
    const retry = container.querySelector('[role="alert"] button')
    expect(retry).not.toBeNull()
    await act(async () => {
      retry?.dispatchEvent(new MouseEvent('click', { bubbles: true }))
    })
    expect(container.querySelector('[data-testid="ribbon-ok"]')?.textContent).toBe('Ribbon OK')
  })
})
