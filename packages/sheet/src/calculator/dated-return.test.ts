import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 preserves annual returns when absolute cash flows overflow their sum [cap:FN-XIRR]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      {
        A1: 0,
        A2: -100,
        A3: 110,
        B1: 40_000,
        B2: 40_100,
        B3: 40_465,
        C1: '=ROUND(XIRR(A1:A3,B1:B3,0.2),6)',
      },
      { calculation: { date1904 } },
    )
    expect(book.value('C1')).toBe(0.1)
    book.type({ A2: -1e308, A3: 1.1e308 })
    expect(book.value('C1')).toBe(0.1)
    book.type({ A3: 9e307 })
    expect(book.value('C1')).toBe(-0.1)
    book.type({ A3: -9e307 })
    expect(book.value('C1')).toBe('#NUM!')
  }
})
