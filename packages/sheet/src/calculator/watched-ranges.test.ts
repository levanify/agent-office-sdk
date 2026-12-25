import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('T06 recalculates formulas over areas of every shape when one cell in them changes', () => {
  const book = worked({
    J1: '=SUM(A3:C4)',
    J2: '=SUM(5:5)',
    J3: '=SUM(D:D)',
    J4: '=SUM(A6:XFD200)',
    J5: '=SUM(E6:F90000)',
    L300: '=SUM(A400:XFD1048576)',
  })
  book.type({ B4: 1, XFD5: 2, D900000: 4, ZZ150: 8, E80000: 16, XFA1000000: 32 })
  expect(book.values('J1', 'J2', 'J3', 'J4', 'J5', 'L300')).toEqual([1, 18, 4, 8, 16, 52])
  book.type({ B4: null, XFD5: 3, D900000: 5, ZZ150: 9, E80000: 17, XFA1000000: 33 })
  expect(book.values('J1', 'J2', 'J3', 'J4', 'J5', 'L300')).toEqual([0, 20, 5, 9, 17, 55])
})
