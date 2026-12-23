import { isRefusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { legacyFixture } from './legacy-fixture.ts'

it('F01 reads the visible XLS trailing default width without inventing a 257th column [cap:SH-74]', () => {
  const bytes = legacyFixture()
  const offset = bytes.indexOf(Buffer.from([0x12, 0, 2, 0, 0, 0, 3, 2]), 1536)
  if (offset < 0) throw Error('Missing worksheet protection record')
  bytes.copyWithin(offset + 16, offset, bytes.length - 16)
  Buffer.from([0x7d, 0, 12, 0, 37, 0, 0, 1, 0, 8, 0, 0, 0, 0, 0, 0]).copy(bytes, offset)
  let id = 0
  const book = workbooks.importOffice(bytes, 'Visible.xls', {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'row' + ++id },
      linked: () => undefined,
      upload: () => undefined,
    }),
  })
  expect(book).not.toHaveProperty('refused')
  if (isRefusal(book)) throw Error(book.message)
  try {
    expect(book.exportXls()).not.toHaveProperty('refused')
    const range = book.range('Plan!D1')
    if (isRefusal(range)) throw Error(range.message)
    const read = range.read()
    if (isRefusal(read)) throw Error(read.message)
    expect(read.cells[0]?.[0]?.value).toBe(8.75)
  } finally {
    book.dispose()
  }
})
