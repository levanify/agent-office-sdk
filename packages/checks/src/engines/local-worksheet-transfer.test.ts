import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'cell' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
it('T14 transfers selected worksheet values with explicit locale and encoding through the public workbook SDK [cap:SH-76]', () => {
  const book = workbooks.create('Receipts', host())
  try {
    const state = () => value(value(book.range('Sheet1!A1:J1')).read()).cells
    const empty = state()
    const values = ['=2+3', '0012', 1.235, '1.235', '1,235', 'London, UK', 'A\tB', 'C\nD', '"quoted"', '☎🛵']
    value(value(book.range('Sheet1!A1:J1')).set([values]))
    const original = state()
    const revision = book.revision
    for (const locale of ['en-US', 'de-DE'] as const)
      for (const encoding of ['utf-8', 'utf-16le'] as const)
        for (const format of ['csv', 'tsv'] as const) {
          const output = value(book.exportDelimited(format, 'Sheet1', { locale, encoding }))
          expect(output.ending).toBe(format)
          const reopened = value(
            workbooks.importOffice(output.bytes, 'Transfer.' + format, host(), {
              locale,
              encoding,
              delimiter: format === 'csv' ? 'comma' : 'tab',
            }),
          )
          try {
            const row = value(value(reopened.range('Sheet1!A1:J1')).read()).cells[0]
            expect(row?.map((cell) => cell.value)).toEqual([5, ...values.slice(1)])
            expect(row?.[0]?.formula).toBeUndefined()
          } finally {
            reopened.dispose()
          }
        }
    expect(book.exportDelimited('csv', 'Sheet1!A1')).toMatchObject({ refused: 'invalid' })
    expect(isRefusal(book.exportDelimited('tsv', 'Missing'))).toBe(true)
    expect(book.revision).toBe(revision)
    value(book.undo())
    expect(state()).toEqual(empty)
    value(book.redo())
    expect(state()).toEqual(original)
  } finally {
    book.dispose()
  }
  expect(isRefusal(book.exportDelimited('csv'))).toBe(true)
})
