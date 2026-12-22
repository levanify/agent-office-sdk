import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(reply: T | Refusal): T {
  if (isRefusal(reply)) throw new Error(reply.message)
  return reply
}
it('S08 removes only the child marker on ungroup and restores both levels on undo [cap:SH-06]', () => {
  const book = workbooks.create('Summary', { context: shelfContext })
  const markers = () => {
    const xml = OfficePackage.open(accepted(book.exportOffice()).bytes).text('xl/worksheets/sheet1.xml') ?? ''
    return Array.from(xml.matchAll(/<row\b(?=[^>]*collapsed="1")[^>]*\br="(\d+)"/g), (m) => Number(m[1]))
  }
  accepted(
    book.edit([
      { edit: 'setGroup', rows: 'Sheet1!2:6', level: 1 },
      { edit: 'setGroup', rows: 'Sheet1!3:4', level: 2, closed: true },
      { edit: 'setGroup', rows: 'Sheet1!2:6', closed: true },
    ]),
  )
  expect(markers()).toEqual([5, 7])
  accepted(book.edit([{ edit: 'setGroup', rows: 'Sheet1!3:4', level: 1 }]))
  expect(markers()).toEqual([7])
  accepted(book.undo())
  expect(markers()).toEqual([5, 7])
  accepted(book.redo())
  expect(markers()).toEqual([7])
  book.dispose()
})
