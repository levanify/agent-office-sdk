import { isRefusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

it('S25 accepts two numbers as the values of a checkbox and adds them up [cap:SH-25] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const context = shelfContext(),
    book = workbooks.create('Numbers', { context: () => context })
  const rule = { allow: 'checkbox', checked: 2.5, unchecked: 0 }
  const answer = book.edit([
    { edit: 'setCells', at: 'Sheet1!A1', values: [[2.5, '=SUM(A1:A2)'], [2.5]] },
    { edit: 'setInputRule', range: 'Sheet1!A1:A2', rule } as never,
  ])
  expect(isRefusal(answer) ? answer.message : 'done').toBe('done')
  const place = book.range('Sheet1!B1')
  if (isRefusal(place)) throw new Error(place.message)
  const read = place.read()
  if (isRefusal(read)) throw new Error(read.message)
  expect(read.cells[0]?.[0]?.value).toBe(5)
  book.dispose()
})
