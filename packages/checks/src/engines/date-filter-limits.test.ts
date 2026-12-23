import { isRefusal, type FilterAsk, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { unpackFiles } from '@office/ooxml'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
const range = 'Sheet1!A1:C6'
function deals() {
  const context = shelfContext(),
    host = { context: () => context },
    book = workbooks.create('Orders', host)
  accepted(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Record', 'Team', 'Date'],
          ['pen', 'North', 45001],
          ['desk', 'North', 45003],
          ['bag', 'South', 45007],
          ['pad', 'North', 45007],
          ['ink', 'South', 45008],
        ],
      },
      { edit: 'setStyle', range: 'Sheet1!C2:C6', numberFormat: 'yyyy-mm-dd' },
    ]),
  )
  return book
}
function hidden(book: ReturnType<typeof deals>) {
  const xml = new TextDecoder().decode(unpackFiles(accepted(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml'))
  return [...xml.matchAll(/<row [^>]*r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]))
}
it('S13 compares a date column with a date that is written as text and leaves a column of texts to text order [cap:SH-20] [cap:CMD-SPREADSHEET-SET-FILTER]', () => {
  const book = deals()
  try {
    const by = (value: string, is: 'greaterThanOrEqual' | 'lessThan' = 'greaterThanOrEqual') =>
      ({ edit: 'setFilter', range, columns: [{ column: 'Date', conditions: [{ is, value }] }] }) satisfies WorkbookEdit
    accepted(book.edit([by('2023-03-18')]))
    expect(hidden(book)).toEqual([2])
    const xml = new TextDecoder().decode(
      unpackFiles(accepted(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml'),
    )
    expect(xml).toContain('<customFilter operator="greaterThanOrEqual" val="45003"/>')
    accepted(book.edit([by('2023-03-22', 'lessThan')]))
    expect(hidden(book)).toEqual([4, 5, 6])
    accepted(
      book.edit([
        { edit: 'setFilter', range, columns: null },
        {
          edit: 'setCells',
          at: 'Sheet1!C2',
          values: ['2023-01-01', '2023-04-01', '2023-05-01', '2023-01-02', '2023-06-01'].map((text) => [
            { kind: 'text' as const, text },
          ]),
        },
        by('2023-03-18'),
      ]),
    )
    expect(hidden(book)).toEqual([2, 5])
  } finally {
    book.dispose()
  }
})
