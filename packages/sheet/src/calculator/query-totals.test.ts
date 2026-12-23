import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 keeps grouped sums and averages finite after large partial sums cancel [cap:SH-35] [cap:FN-QUERY]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      {
        A1: 'East',
        B1: 1e308,
        C1: true,
        A2: 'East',
        B2: '=B1',
        C2: true,
        A3: 'West',
        B3: '=B1',
        C3: true,
        A4: 'East',
        B4: '=-B1',
        C4: true,
        A5: 'West',
        B5: '=B1',
        C5: true,
        A6: 'East',
        B6: '=NA()',
        C6: false,
        A7: 'West',
        B7: 'pending',
        C7: true,
        A8: 'East',
        B8: null,
        C8: true,
        D1: '=QUERY(A1:C8,"select A,sum(B),avg(B),count(B),min(B),max(B) where C = true group by A order by A")',
        D4: '=QUERY({1E308;1E308;-1E308},"select sum(A),avg(A)")',
        D5: '=QUERY({1E16;1;-1E16},"select sum(A),avg(A)")',
      },
      { calculation: { date1904 } },
    )
    for (const x of [1e308, -1e308]) {
      book.type({ B1: x })
      expect(book.values('D1', 'E1', 'F1', 'G1', 'H1', 'I1')).toEqual(['East', x, x / 3, 3, -1e308, 1e308])
      expect(book.values('D2', 'E2', 'F2', 'G2', 'H2', 'I2')).toEqual(['West', '#NUM!', x, 3, x, x])
      expect(book.values('D4', 'E4', 'D5', 'E5')).toEqual([1e308, 1e308 / 3, 0, 0])
    }
    book.type({ C6: true })
    expect(book.values('E1', 'F1', 'G1')).toEqual(['#N/A', '#N/A', '#N/A'])
    book.type({ B1: 60, C6: false })
    expect(book.values('E1', 'F1', 'E2', 'F2')).toEqual([60, 20, 120, 60])
  }
})
