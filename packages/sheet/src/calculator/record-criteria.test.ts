import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 distinguishes logical record criteria from text [cap:FN-DGET]', () => {
  const book = worked({
    A1: 'Key',
    B1: 'V',
    A2: true,
    B2: 1,
    A3: false,
    B3: 2,
    C1: 'Key',
    C2: '="=TRUE"',
    D1: '=DGET(A1:B3,2,C1:C2)',
  })
  expect(book.value('D1')).toBe('#VALUE!')
  book.type({ C2: 'FALSE' })
  expect(book.value('D1')).toBe('#VALUE!')
  book.type({ C2: false })
  expect(book.value('D1')).toBe(2)
})

it('N05 distinguishes empty criteria columns and empty text [cap:FN-DGET]', () => {
  const book = worked({
    A1: 'Key',
    B1: 'V',
    B2: 1,
    A3: 'word',
    B3: 2,
    A4: 0,
    B4: 3,
    C1: 'Key',
    C2: '=""',
    E1: '=DGET(A1:B4,2,C1:D2)',
  })
  expect(book.value('E1')).toBe(2)
  book.type({ C2: '="="' })
  expect(book.value('E1')).toBe(1)
  book.type({ D2: '=""' })
  expect(book.value('E1')).toBe('#VALUE!')
})

it('N05 matches error criteria by exact spreadsheet code [cap:FN-DGET]', () => {
  const book = worked({
    A1: 'Key',
    B1: 'V',
    A2: '=NA()',
    B2: 1,
    A3: '=1/0',
    B3: 2,
    C1: 'Key',
    C2: '=NA()',
    D1: '=DGET(A1:B3,2,C1:C2)',
  })
  expect(book.value('D1')).toBe(1)
  book.type({ C2: '=1/0' })
  expect(book.value('D1')).toBe(2)
  book.type({ C2: '=SQRT(-1)' })
  expect(book.value('D1')).toBe('#VALUE!')
})

it('N05 resolves numeric criteria headings by value [cap:FN-DGET]', () => {
  const book = worked({
    A1: 'Source',
    B1: 7,
    A2: 'yes',
    B2: 1,
    A3: 'no',
    B3: 2,
    C1: 7,
    C2: 1,
    D1: '=DGET(A1:B3,1,C1:C2)',
  })
  expect(book.value('D1')).toBe('yes')
  book.type({ C1: '7' })
  expect(book.value('D1')).toBe('yes')
  book.type({ C1: 2 })
  expect(book.value('D1')).toBe('#VALUE!')
})
