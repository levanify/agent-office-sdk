import { expect, it } from 'vitest'
import { writtenWorkbook, type WrittenCell } from '../calculator/written-workbook.ts'
import { columnLetters } from '../model/address.ts'
import { findingsIn, runsOf } from './sheet-checks.ts'
import { atOnce } from './slowly.ts'

function found(cells: { readonly [address: string]: WrittenCell }): readonly string[] {
  const book = writtenWorkbook({ sheets: { One: cells } }), [sheet] = book.sheets
  return sheet === undefined ? [] : atOnce(findingsIn(book, sheet)).map((f) => `${f.kind} ${columnLetters(f.at.column)}${f.at.row}`)
}
it('S17 finds the one formula in a row that differs from both neighbours', () => {
  expect(found({ B2: '=B1*2+A1', C2: '=C1*3+B1', D2: '=D1*2+C1' }).filter((f) => f.startsWith('differs'))).toEqual(['differs C2'])
  expect(found({ B2: '=B1', C2: '=C1', D2: '=D1' })).toEqual([])
  expect(found({ B2: '=$A$1', C2: '=$A$1', D2: '=$A$1' })).toEqual([])
})
it('S17 finds numbers that are typed in a formula, and leaves alone those that say how a function works', () => {
  expect(found({ A1: '=B1*1.05' })).toEqual(['typedNumber A1'])
  expect(found({ A1: '=B1+250' })).toEqual(['typedNumber A1'])
  expect(found({ A1: '=ROUND(B1,2)', A2: '=B1-1', A3: '=-B1', A4: '=B1&"12 * 3"', A5: '=VLOOKUP(B1,C1:F9,4,0)' })).toEqual([])
})
it('S17 finds errors and results that are not current', () => {
  expect(found({ A1: { formula: '=1/0', saved: { error: '#DIV/0!' } } })[0]).toBe('error A1')
})
it('S17 says the same thing about neighbours once, for all of them together', () => {
  const book = writtenWorkbook({ sheets: { One: { A1: '=J1+250', B1: '=K1+250', C1: '=L1+250', E1: '=N1+250', A2: '=J2+250' } } }), runs = runsOf(book.sheets.flatMap((sheet) => atOnce(findingsIn(book, sheet)).filter((f) => f.kind === 'typedNumber')))
  expect(runs.map(({ at, here }) => here ?? `${columnLetters(at.column)}${at.row}`)).toEqual(['A1:C1', 'E1', 'A2'])
})
