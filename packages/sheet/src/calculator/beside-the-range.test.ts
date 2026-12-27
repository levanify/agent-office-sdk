import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('S14 leaves out the cell below a range that runs past the last used column', () => {
  const made = worked({
    A1: 1,
    A2: 2,
    A3: 9,
    A5: '=SUMIF(A1:H2,"<>0")',
    B5: '=AVERAGEIF(A1:H2,"<>0")',
    C5: '=SUMIFS(A1:H2,A1:H2,"<>7")',
    D5: '=MAXIFS(A1:H2,A1:H2,"<>7")',
    A6: '=COUNTIF(A1:H2,"<>0")',
    B6: '=SUMIF(A2:H2,"<>5")',
    C6: '=SUMIF(A1:A2,"<>0")',
    D6: '=SUMIF(J1:Q2,"",A1:H2)',
  })
  expect(made.values('A5', 'B5', 'C5', 'D5', 'A6', 'B6', 'C6', 'D6')).toEqual([3, 1.5, 3, 2, 16, 2, 3, 3])
})
