import { describe, expect, it } from 'vitest'
import { typedCell, type HeldKey } from '../src/renderer/typed-before-load'

const keys = (...names: string[]): HeldKey[] =>
  names.map((name) => ({
    key: name.replace(/^(Shift|Alt)\+/, ''),
    shiftKey: name.startsWith('Shift+'),
    altKey: name.startsWith('Alt+'),
  }))

describe('typedCell', () => {
  it('keeps every held character, with corrections', () => {
    expect(typedCell(keys('9', '8', 'x', 'Backspace', 'Shift', '7'))).toEqual({
      text: '987',
      move: null,
      rest: [],
    })
  })

  it('ends the cell at the key that leaves it and keeps what follows', () => {
    expect(typedCell(keys('1', 'Shift+Tab', '2'))).toEqual({
      text: '1',
      move: { rows: 0, columns: -1, key: 'Tab' },
      rest: keys('2'),
    })
    expect(typedCell(keys('1', 'Alt+Enter', '2', 'Enter')).text).toBe('1\n2')
  })

  it('drops the text on Escape', () => {
    expect(typedCell(keys('1', 'Escape'))).toEqual({ text: null, move: null, rest: [] })
  })
})
