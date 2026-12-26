import { expect, it } from 'vitest'
import type { WrittenCell } from './written-workbook.ts'
import { worked } from './worked-workbook.ts'

it('N02 adds the cells beside blanks that lie past the last filled one [cap:FN-SUMIFS]', () => {
  const book = worked({
    B1: 5,
    B9: 12,
    B10: 8,
    D1: '=SUMIFS(B1:B10,C3:C12,"")',
    D2: '=AVERAGEIFS(B1:B10,C3:C12,"=")',
    D3: '=SUMIF(C1:C10,"",B1:B10)',
    D4: '=COUNTIFS(C3:C12,"")',
    C3: 'x',
  })
  expect(book.values('D1', 'D2', 'D3', 'D4')).toEqual([20, 10, 25, 9])
})
it('N02 finds the first of the nearest numbers that show the same [cap:FN-XLOOKUP]', () => {
  const cells: Record<string, WrittenCell> = { A3: 0.1 + 0.2, B3: 'first', A5: 0.3, B5: 'second' }
  for (let row = 6; row <= 120; row++) cells[`A${row}`] = row
  for (let row = 1; row <= 5; row++) cells[`D${row}`] = `=XLOOKUP(${0.2 + row / 1_000},A1:A120,B1:B120,"none",1,1)`
  expect(worked(cells).values('D1', 'D2', 'D3', 'D4', 'D5')).toEqual(['first', 'first', 'first', 'first', 'first'])
})
