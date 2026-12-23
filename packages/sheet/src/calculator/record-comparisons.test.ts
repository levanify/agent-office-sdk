import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 moves relative DGET comparisons while keeping fixed rows and tracking edits [cap:FN-DGET]', () => {
  const book = worked({
    A1: 'Team',
    B1: 'Score',
    A2: 'Red',
    B2: 6,
    A3: 'Green',
    B3: 7,
    A4: 'Blue',
    B4: 8,
    D1: 'Keep',
    D2: '=B1<$H$1',
    H1: 7,
    J2: 5,
    J3: 6,
    J4: 1,
    G1: '=DGET(A1:B4,"Team",D1:E2)',
  })
  expect(book.value('G1')).toBe('Green')
  book.type({ D1: undefined, D2: '=$J2*2<H$1' })
  expect(book.values('D2', 'G1')).toEqual([false, 'Blue'])
  book.type({ J4: 4 })
  expect(book.values('D2', 'G1')).toEqual([false, '#VALUE!'])
  book.type({ H1: 9 })
  expect(book.values('D2', 'G1')).toEqual([false, 'Blue'])
  book.type({ J3: 3 })
  expect(book.value('G1')).toBe('#NUM!')
  book.type({ E1: 'Score', E2: '<8' })
  expect(book.value('G1')).toBe('Green')
  book.type({ D2: '=B2/2=3', J3: undefined, J4: undefined })
  expect(book.value('G1')).toBe('Red')
  book.type({ D2: '=1/(B2-6)>0' })
  expect(book.value('G1')).toBe('Green')
  book.type({ D2: true })
  expect(book.value('G1')).toBe('#VALUE!')
})
