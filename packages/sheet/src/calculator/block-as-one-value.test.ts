import { expect, it } from 'vitest'
import { worked, WorkedWorkbook } from './worked-workbook.ts'

it('F04 takes the value of the own row and column from a block of cells', () => {
  const book = worked({
    A1: 1,
    B1: 2,
    C1: 3,
    A2: 4,
    B2: 5,
    C2: 6,
    A3: 7,
    B3: 8,
    C3: 9,
    E2: '=@A1:C3',
    B5: '=@A1:C3',
    D3: '=@A1:A9',
    B6: '=@A2:C2',
    E9: '=@A2:C2',
  })
  expect(book.values('E2', 'B5', 'D3', 'B6', 'E9')).toEqual(['#VALUE!', '#VALUE!', 7, 5, '#VALUE!'])
})
it('F04 adds two blocks of other sheets cell by cell', () => {
  const sum = '=@One!A1:B2+@Two!A1:B2',
    book = new WorkedWorkbook({
      sheets: {
        S: { A1: sum, B1: sum, A2: sum, B2: sum, C2: '=@One!A1:B2' },
        One: { A1: 1, B1: 0, A2: 0, B2: 1 },
        Two: { A1: 2, B1: 3, A2: 5, B2: 4 },
      },
    })
  book.settle()
  expect(book.values('A1', 'B1', 'A2', 'B2', 'C2')).toEqual([3, 3, 5, 5, '#VALUE!'])
})
