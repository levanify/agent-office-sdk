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
const answer = (book: Book, edit: Parameters<Book['edit']>[0][number]) => {
  const said = book.edit([edit])
  return isRefusal(said) ? said.refused : 'done'
}
const flow = () => {
  const book = workbooks.create('Flow', author)
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Month', 'Net'],
          ['May', 14],
          ['June', 18],
        ],
      },
      { edit: 'addChart', kind: 'line', on: 'Sheet1!E2', name: 'Trend', data: { range: 'Sheet1!A1:B3' } },
      { edit: 'addShape', at: 'Sheet1!A6', name: 'Start', kind: 'rect', text: 'Open', width: 80, height: 36 },
      { edit: 'addShape', at: 'Sheet1!A12', name: 'Finish', kind: 'ellipse', text: 'Shipped', width: 80, height: 36 },
    ]),
  )
  done(book.edit([{ edit: 'addShape', kind: 'connector', name: 'Next', from: 'Sheet1!Start', to: 'Sheet1!Finish' }]))
  return book
}
const attached = (book: Book) => {
  const drawings = [...unpackFiles(done(book.exportOffice()).bytes)]
      .filter(([path]) => path.startsWith('xl/drawings/drawing'))
      .map(([, file]) => new TextDecoder().decode(file)),
    connector = drawings.join('').match(/<xdr:cxnSp[ >].*?<\/xdr:cxnSp>/s)?.[0] ?? ''
  return ['stCxn', 'endCxn'].filter((end) => connector.includes('<a:' + end))
}
const move = { edit: 'moveChartToSheet', chart: 'Sheet1!Trend', name: 'Dashboard', position: 1 } as const

it('S28 keeps shapes off the tab that a chart fills and leaves the joined ones on their sheet [cap:SH-15]', () => {
  const book = flow()
  book.edit([move])
  expect([
    answer(book, {
      edit: 'addShape',
      at: 'Dashboard!A6',
      name: 'Note',
      kind: 'rect',
      text: 'New',
      width: 80,
      height: 36,
    }),
    answer(book, { edit: 'placeOnSheet', shape: 'Sheet1!Start', at: 'Dashboard!B2' }),
    answer(book, { edit: 'placeOnSheet', shape: 'Sheet1!Start', at: 'Sheet1!C6' }),
    attached(book),
  ]).toEqual(['not_allowed', 'not_allowed', 'done', ['stCxn', 'endCxn']])
  book.dispose()
})

it('S28 does not place a chart that fills its own tab [cap:CMD-SPREADSHEET-PLACE-ON-SHEET]', () => {
  const book = flow(),
    chart = done(book.outline('Sheet1!Trend')).outline[0]?.id ?? ''
  book.edit([move])
  const placed = book.edit([{ edit: 'placeOnSheet', shape: chart, width: 200, height: 100 }])
  expect(isRefusal(placed) ? placed.refused : 'placed').toBe('not_allowed')
  book.dispose()
})
