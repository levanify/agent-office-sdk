import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { workbooks } from '../../public.ts'

const host = { context: shelfContext }
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
it.each([
  ['0.0x', '2.6x'],
  ['0.0x_);\\(0.0x\\);0.0x_);@_)', '2.6x '],
  ['0.0"x"', '2.6x'],
  ['0.0 "times x"', '2.6 times x'],
  ['0.0\\x', '2.6x'],
  ['0.0X', '2.6X'],
])('T04 takes %s for a multiple as Excel does', (numberFormat, shown) => {
  const book = workbooks.create('Deal', host)
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[2.6]] }]))
  done(book.edit([{ edit: 'setStyle', range: 'Sheet1!A1', numberFormat }]))
  expect(done(done(book.range('Sheet1!A1')).read()).cells[0]?.[0]).toMatchObject({ shown })
})
it.each(['0.0 units', '0.0x"', 'max 0'])('T04 refuses %s, which means nothing to Excel', (numberFormat) => {
  const book = workbooks.create('Deal', host)
  expect(book.edit([{ edit: 'setStyle', range: 'Sheet1!A1', numberFormat }])).toHaveProperty('refused', 'invalid')
})
