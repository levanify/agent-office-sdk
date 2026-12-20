import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function success<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('N05 S10 recalculates the clock fraction on a reopened workbook and restores the prior time [cap:FN-TIMEVALUE]', () => {
  let count = 0
  const host = { context: () => ({ now: '2026-12-20T00:00:00.000Z', author: 'owner', ids: { next: () => 'clock' + ++count }, linked: () => undefined, upload: () => undefined }) }
  const book = workbooks.create('Time', host)
  success(success(book.range('Sheet1!A1:B1')).set([['2:24 AM', '=TIMEVALUE(A1)']]))
  const bytes = success(book.exportOffice()).bytes
  const copy = success(workbooks.importOffice(bytes, 'Time.xlsx', host))
  const value = () => success(success(copy.range('Sheet1!B1')).read()).cells[0]?.[0]?.value
  expect(value()).toBe(0.1)
  success(success(copy.range('Sheet1!A1')).set([['6:45 PM']]))
  expect(value()).toBe(0.78125)
  success(copy.undo())
  expect(value()).toBe(0.1)
  success(copy.redo())
  expect(value()).toBe(0.78125)
  copy.dispose()
  book.dispose()
})
