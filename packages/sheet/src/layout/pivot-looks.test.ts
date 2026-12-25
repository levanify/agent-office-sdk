import { expect, it } from 'vitest'
import { TableLooks } from '../calculator/table-looks.ts'
import { doing, made } from '../changing/trying-edits.ts'

it('S11 gives the headings and the total of a pivot table the usual look of Excel', () => {
  const cells = { A1: 'Region', B1: 'Quarter', C1: 'Sales', A2: 'West', B2: 'Q2', C2: 5, A3: 'East', B3: 'Q1', C3: 7 },
    file = doing(made({ S: cells }), {
      edit: 'setPivot',
      at: 'S!E2',
      source: 'S!A1:C3',
      rows: 'Region',
      columns: 'Quarter',
      values: 'Sales',
    }),
    book = file.reader,
    sheet = book.sheets[0]
  if (sheet === undefined) throw new Error('The sheet is missing')
  const looks = new TableLooks(book, sheet),
    bold = (row: number, column = 5) => looks.dress(row, column, book.style(0)).font.bold
  expect([1, 2, 3, 4, 5, 6, 7].map((row) => bold(row))).toEqual([false, true, true, false, false, true, false])
  expect(looks.dress(2, 8, book.style(0)).fill.pattern).toBe('solid')
  expect(bold(2, 9)).toBe(false)
})
