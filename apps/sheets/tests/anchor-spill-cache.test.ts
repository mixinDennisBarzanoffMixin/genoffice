import { describe, expect, it } from 'vitest'
import { containsUnresolvedNames } from '../src/shared/formula-references'
import { formulaCellKeepsCache } from '../src/renderer/univer-sync'

describe('a stored result and whether the grid calculates again', () => {
  it('spills a dynamic array saved as its anchor alone, and keeps a stored spill', () => {
    const formula = '=FILTER(A2:A4,B2:B4>15)'
    expect(formulaCellKeepsCache({ formula, arrayRef: 'G2', value: 'South' })).toBe(false)
    expect(formulaCellKeepsCache({ formula, arrayRef: 'G2:G3', value: 'South' })).toBe(true)
    // a one-cell array formula that cannot spill keeps what Excel stored
    expect(formulaCellKeepsCache({ formula: '=SUM(A1:A3*2)', arrayRef: 'B1', value: 12 })).toBe(true)
  })

  it('does not take the names LET and LAMBDA bind for defined names', () => {
    expect(containsUnresolvedNames('=LET(total,SUM(B2:B4),total*2)')).toBe(false)
    expect(containsUnresolvedNames('=LAMBDA(a,[b],IF(ISOMITTED(b),a,a+b))(5)')).toBe(false)
    expect(containsUnresolvedNames('=LET(total,SUM(B2:B4),total*rate)')).toBe(true)
    expect(formulaCellKeepsCache({ formula: '=LET(q,B2,q+B3)', value: 30 })).toBe(false)
  })
})
