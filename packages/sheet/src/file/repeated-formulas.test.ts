import { expect, test } from 'vitest'
import { patternOf } from './repeated-formulas.ts'

const words = (text: string, row: number, column: number): string | undefined => patternOf(text, row, column)?.words

test('T06 a formula copied down or across has the same pattern', () => {
  expect(words("SUM(B2:B$9)*'Net debt A1'!$C$4+1E5", 10, 2)).toBe(words("SUM(D5:D$9)*'Net debt A1'!$C$4+1E5", 13, 4))
  expect(words('A1+1', 2, 1)).not.toBe(words('A1+1', 3, 1))
  expect(words('$A1', 2, 1)).not.toBe(words('A$1', 2, 1))
})
test('T06 a range that turns over while it is copied has a pattern of its own', () => {
  expect(words('SUM($A$5:A9)', 10, 2)).not.toBe(words('SUM($A$5:A3)', 4, 2))
  expect(words('SUM(C1:$B1)', 1, 4)).not.toBe(words('SUM(A1:$B1)', 1, 2))
})
test('T06 words that only look like a cell stay as they are', () => {
  const text = 'LOG10(2)&"A1"&Rate_B2&FY24!C5&x.A1'
  expect(patternOf(text, 1, 1)?.references).toBe(1)
  expect(words(text, 1, 1)).toContain('&"A1"&Rate_B2&FY24!')
})
test('T06 whole rows and columns, tables, other letters and places outside the sheet are read in full', () => {
  for (const text of [
    'SUM(A:A)',
    'SUM(1:3)',
    'SUM(A1:INDEX(B1:B9,2))',
    'SUM(Sales[Net])',
    '[1]Rates!A1',
    'Größe!A1',
    'XFE1+1',
    'A0+1',
    'SUM(A1:A1048576)',
    'SUM(A1:XFD1)',
  ])
    expect(patternOf(text, 1, 1)).toBeUndefined()
})
