import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 switches a circular date branch off again and rounds into March under both workbook epochs [cap:SH-32]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      {
        A1: true,
        A2: '=IF(A1,DATE(2024,3,0),A2)',
        A3: '=TEXT(A2,"yyyy-mm-dd")',
        A4: '=TEXT(A2+0.999999999,"yyyy-mm-dd hh:mm:ss.000")',
        A5: '=IF(A1,TEXT(3.5,"0.00"),TEXT(9.5,"0.00"))',
      },
      { calculation: { date1904 } },
    )
    const check = () => {
      expect(book.values('A2', 'A3', 'A4', 'A5')).toEqual([
        date1904 ? 43889 : 45351,
        '2024-02-29',
        '2024-03-01 00:00:00.000',
        '3.50',
      ])
      expect(book.states('A2', 'A3', 'A4', 'A5')).toEqual(['calculated', 'calculated', 'calculated', 'calculated'])
    }
    check()
    book.type({ A1: false })
    expect(book.states('A2', 'A3', 'A4', 'A5')).toEqual(['out_of_date', 'missing', 'missing', 'calculated'])
    expect(book.value('A5')).toBe('9.50')
    book.type({ A1: true })
    check()
  }
})

it('N05 refreshes duplicate entries in a long schedule and preserves lookup errors over missing fallbacks [cap:SH-33]', () => {
  const numbers = Array.from({ length: 130 }, (_, index) => index + 1)
  const book = worked({
    ...Object.fromEntries(numbers.map((i) => ['A' + i, i])),
    ...Object.fromEntries(numbers.map((i) => ['B' + i, 'item' + i])),
    A66: 65,
    C1: '=VLOOKUP(65,A1:B130,2,FALSE)',
    C2: '=INDEX(B1:B130,MATCH(65,A1:A130,0))',
    C3: '=XLOOKUP(65,A1:A130,B1:B130,NA(),0,1)',
    C4: '=XLOOKUP(65,A1:A130,B1:B130,1/0,0,-1)',
    D1: '=XLOOKUP(66,A1:A130,B1:B130,"missing",-1,-1)',
    D2: '=XLOOKUP(66,A1:A130,B1:B130,"missing",1)',
    D3: '=XLOOKUP(66,A1:A130,B1:B130,"missing")',
    D4: '=XLOOKUP(NA(),A1:A130,B1:B130,"missing")',
    D5: '=XLOOKUP(1/0,A1:A130,B1:B130,"missing")',
  })
  const exact = () => book.values('C1', 'C2', 'C3', 'C4')
  const approximate = () => book.values('D1', 'D2', 'D3', 'D4', 'D5')
  expect(exact()).toEqual(['item65', 'item65', 'item65', 'item66'])
  expect(approximate()).toEqual(['item66', 'item67', 'missing', '#N/A', '#DIV/0!'])
  book.type({ A66: 66, B65: 'changed' })
  expect(exact()).toEqual(['changed', 'changed', 'changed', 'changed'])
  expect(approximate()).toEqual(['item66', 'item66', 'item66', '#N/A', '#DIV/0!'])
  book.type({ A65: 64, B66: 'paid' })
  expect(exact()).toEqual(['#N/A', '#N/A', '#N/A', '#DIV/0!'])
  expect(approximate()).toEqual(['paid', 'paid', 'paid', '#N/A', '#DIV/0!'])
})
