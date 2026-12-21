import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 joins all transposed values regardless of the used rows [cap:FN-CONCAT]', () => {
  const book = worked({
    A1: 2,
    B1: 3,
    C1: '=CONCAT(TRANSPOSE(A1:B3))',
    D1: '=CONCAT(TRANSPOSE(1/A1:A3))',
    E1: '=CONCAT(A1:B3)',
    F1: '=CONCAT(TRANSPOSE(A1:A3&""))',
    G1: '=LEN(CONCAT(TRANSPOSE(A1:A32767)))',
    H1: '=CONCAT(TRANSPOSE(A1:A32768))',
  })
  expect(book.value('C1')).toBe('200300')
  expect(book.values('D1', 'E1', 'F1', 'G1', 'H1')).toEqual(['#DIV/0!', '23', '2', 32767, '#VALUE!'])
  book.type({ D3: 7 })
  expect(book.value('C1')).toBe('200300')
  book.type({ A3: 4 })
  expect(book.value('C1')).toBe('204300')
})

it('N05 joins calculated zeros with separators when skipping blanks [cap:FN-TEXTJOIN]', () => {
  const book = worked({
    A1: 2,
    B1: 3,
    C1: '=TEXTJOIN(",",TRUE,TRANSPOSE(A1:B3))',
    D1: '=TEXTJOIN(",",FALSE,TRANSPOSE(A1:B3))',
    E1: '=TEXTJOIN(",",TRUE,A1:B3)',
    F1: '=TEXTJOIN(",",TRUE,TRANSPOSE(1/A1:A3))',
  })
  expect(book.value('C1')).toBe('2,0,0,3,0,0')
  expect(book.values('D1', 'E1', 'F1')).toEqual(['2,0,0,3,0,0', '2,3', '#DIV/0!'])
  book.type({ A3: 4 })
  expect(book.value('C1')).toBe('2,0,4,3,0,0')
})
