import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function done<T>(reply: T | Refusal): T {
  if (isRefusal(reply)) throw new Error(reply.message)
  return reply
}
const options = { context: shelfContext }
const sheet = 'Sheet1'
const rule = { edit: 'protectSheet', sheet, on: true, editable: 'Sheet1!A1:I12' } as const
function prepare() {
  const book = workbooks.create('Costs', options)
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Team', 'Area', 'Amount'],
          ['Z', 'East', 10],
          ['A', 'West', 20],
        ],
      },
    ]),
  )
  return book
}
it('S18 permits the built-in hyperlink style to follow undo and redo with link permission alone [cap:SH-70]', () => {
  const book = prepare()
  done(book.edit([{ ...rule, allowed: ['insertHyperlinks'] }]))
  done(book.edit([{ edit: 'setHyperlink', at: 'Sheet1!B2', to: 'https://example.com/report' }]))
  expect(book.undo()).not.toHaveProperty('refused')
  expect(book.redo()).not.toHaveProperty('refused')
  book.dispose()
})
it('S18 permits generated pivot output to follow undo and redo with pivot permission alone [cap:SH-70]', () => {
  const book = prepare()
  done(
    book.edit([
      { edit: 'setTable', name: 'Data', range: 'Sheet1!A1:C3' },
      { ...rule, allowed: ['pivotTables'] },
    ]),
  )
  done(
    book.edit([{ edit: 'setPivot', at: 'Sheet1!F2', source: 'Data', rows: 'Team', columns: 'Area', values: 'Amount' }]),
  )
  expect(book.undo()).not.toHaveProperty('refused')
  expect(book.redo()).not.toHaveProperty('refused')
  book.dispose()
})
