import { isRefusal, type Refusal } from '@office/core'
import { unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

let next = 0
const author = {
  context: () => ({
    now: '2026-12-23T09:00:00.000Z',
    author: 'local',
    ids: { next: () => 'local' + ++next },
    linked: () => undefined,
    upload: () => undefined,
  }),
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const ruled = (book: Book) => {
  const sheet = unpackFiles(done(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml')
  return [...new TextDecoder().decode(sheet).matchAll(/<conditionalFormatting[^>]* sqref="([^"]*)"/g)].map(
    ([, range]) => range,
  )
}

it('S11 S13 carries the colour rule of a table column to the rows typed below it [cap:SH-29]', () => {
  const book = workbooks.create('Orders', author)
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Status', 'Sales'],
          ['Open', 1],
          ['Paid', 2],
        ],
      },
      { edit: 'setTable', name: 'Orders', range: 'Sheet1!A1:B3', filter: true, style: 'TableStyleMedium9' },
      {
        edit: 'setConditionalFormats',
        range: 'Sheet1!B2:B3',
        rules: [{ when: 'value', is: 'lessThan', value: 0, look: { fill: '#CE1234' } }],
      },
    ]),
  )
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A4',
        values: [
          ['Late', -1],
          ['Late', 12],
        ],
      },
    ]),
  )
  expect(ruled(book)).toEqual(['B2:B5'])
  done(book.undo())
  expect(ruled(book)).toEqual(['B2:B3'])
  book.dispose()
})
