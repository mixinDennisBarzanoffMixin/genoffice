import { describe, expect, it } from 'vitest'

import { computesNames } from '../src/renderer/computed-names'

const names: Record<string, string> = {
  total: 'Data!$A$1+Data!$A$2',
  twice: '=Total*2',
  costs: "'My data'!$A$1:$A$3",
  sum: "SUM('My data'!$A$1:$A$3)",
  rate: '0.2',
  greeting: '"A1:B2"',
  rounded: 'ROUND(Total*Rate,2)',
  doubles: 'Costs*2',
  moving: 'OFFSET(Data!$A$1,0,0,3,1)',
  beside: 'Data!A1+1',
  anywhere: '$A$1+1',
  circle: 'Around+1',
  around: 'Circle+1',
  dollars: 'DOLLAR(Data!$A$1)',
  grown0: 'Data!$A$1+1',
  ...Object.fromEntries(
    Array.from({ length: 40 }, (_, at) => [`grown${at + 1}`, `Grown${at}+Grown${at}`]),
  ),
}

const computes = (formula: string) =>
  computesNames(
    formula,
    (name) => names[name.toLowerCase()] ?? null,
    (definition) => !definition.includes('DOLLAR'),
  )

describe('a formula with names', () => {
  it.each([
    '2*Total',
    'Twice+Rate',
    'SUM(Costs)*Rate',
    'SUM(Costs,Total)',
    'Sum',
    'Rounded&Greeting',
    'IF(Total>3,VLOOKUP(Rate,Data!A1:B3,2),SUM(Doubles))',
    'COUNT(Moving)',
    'Grown5',
  ])('is calculated: %s', (formula) => {
    expect(computes(formula)).toBe(true)
  })

  it.each([
    // several cells where Excel takes one of them
    'Costs*2',
    'Costs',
    'SUM(Costs*2)',
    'Doubles+1',
    'Moving',
    // cells that depend on where the formula is
    'Beside',
    'Anywhere',
    // not there, in itself, not supported, in another workbook, or too long
    'Missing+1',
    'Circle',
    'Dollars',
    '[1]Data!A1+Total',
    'Grown40',
  ])('keeps the value of the file: %s', (formula) => {
    expect(computes(formula)).toBe(false)
  })
})
