import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 borrows from the actual February before dropping full years [cap:FN-DATEDIF]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      {
        A1: '=DATE(2011,6,29)',
        B1: '=DATE(2023,2,29)',
        C1: '=DATEDIF(A1,B1,"yd")',
        A2: '=DATE(2010,2,28)',
        B2: '=DATE(2024,3,1)',
        C2: '=DATEDIF(A2,B2,"YD")',
        C3: '=DATEDIF(DATE(2010,3,1),DATE(2024,2,29),"YD")',
        C4: '=DATEDIF(DATE(2012,2,29),DATE(2023,2,28),"YD")',
        C5: '=DATEDIF(DATE(2010,12,31),DATE(2024,1,1),"YD")',
        C6: '=DATEDIF(B1,A1,"YD")',
      },
      { calculation: { date1904 } },
    )
    expect(book.value('C1')).toBe(245)
    expect(book.values('C2', 'C3', 'C4', 'C5', 'C6')).toEqual([2, 365, 365, 1, '#NUM!'])
    book.type({ B1: '=DATE(2024,3,1)' })
    expect(book.value('C1')).toBe(246)
  }
})
