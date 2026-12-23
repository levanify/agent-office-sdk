import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 keeps representable sums after large partial totals cancel [cap:SH-31] [cap:FN-SUM]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      {
        A1: 1e308,
        A2: '=A1',
        A3: '=-A1',
        A4: '=-A1',
        B1: '=SUM(A1:A3)',
        B2: '=SUM(A1:A4)',
        B3: '=SUM(A1,A1,-A1)',
        B4: '=SUM(A1:A2)',
        B5: '=SUM(1E+16,1,-1E+16)',
        B6: '=SUM({1E308,1E308,-1E308})',
        B7: '=SUM(A1,A1,A1,A1,-A1,-A1,-A1,-A1)',
      },
      { calculation: { date1904 } },
    )
    for (const amount of [1e308, -1e308]) {
      book.type({ A1: amount })
      expect(book.values('B1', 'B2', 'B3', 'B4', 'B5', 'B6', 'B7')).toEqual([amount, 0, amount, '#NUM!', 0, 1e308, 0])
    }
    book.type({ A3: '=NA()' })
    expect(book.values('B1', 'B2')).toEqual(['#N/A', '#N/A'])
    book.type({ A1: 3, A3: -1 })
    expect(book.values('B1', 'B2', 'B3', 'B4')).toEqual([5, 2, 3, 6])
  }
})

it('N05 averages full size payments without requiring a representable total [cap:SH-31] [cap:FN-AVERAGE]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      {
        A1: 1e308,
        A2: '=A1',
        A3: '=-A1',
        A4: '=-A1',
        B1: '=AVERAGE(A1:A2)',
        B2: '=AVERAGE(A1:A3)',
        B3: '=AVERAGE(A1:A4)',
        B4: '=AVERAGE(A1,A1,A1,A1)',
        B5: '=AVERAGE({1E308,1E308})',
        B6: '=AVERAGE(C1:C4)',
      },
      { calculation: { date1904 } },
    )
    for (const amount of [1e308, -1e308]) {
      book.type({ A1: amount })
      expect(book.values('B1', 'B2', 'B3', 'B4', 'B5', 'B6')).toEqual([amount, amount / 3, 0, amount, 1e308, '#DIV/0!'])
    }
    book.type({ A3: '=NA()' })
    expect(book.values('B2', 'B3')).toEqual(['#N/A', '#N/A'])
    book.type({ A1: 3, A3: -3 })
    expect(book.values('B1', 'B2', 'B3', 'B4')).toEqual([3, 1, 0, 3])
  }
})
