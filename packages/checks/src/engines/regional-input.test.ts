import { isRefusal, type Refusal } from '@office/core'

import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { legacyFixture } from './legacy-fixture.ts'
function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'row' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw Error(item.message)
  return item
}
function regional(country: number, version = 152511) {
  const bytes = legacyFixture()
  const start = 1536,
    at = bytes.indexOf(Buffer.from([0x85, 0, 12, 0]), start)
  if (at < 0) throw Error('Missing sheet')
  const offset = bytes.readUInt32LE(at + 4)
  bytes.writeUInt32LE(offset + 20, at + 4)
  const insert = start + offset - 4
  bytes.copyWithin(insert + 20, insert, bytes.length - 20)
  Buffer.from([0x8c, 0, 4, 0, 1, 0, country, 0, 0xc1, 1, 8, 0, 0xc1, 1, 0, 0]).copy(bytes, insert)
  bytes.writeUInt32LE(version, insert + 16)
  return value(workbooks.importOffice(bytes, 'Rates.xls', host()))
}
type Book = ReturnType<typeof workbooks.create>
const regular = ['$1,234.50', '#VALUE!', 1234.5, '#VALUE!', '#VALUE!', '#VALUE!', 1234.5, '#VALUE!'] as const
const british = ['#VALUE!', '-£1,234.50', '#VALUE!', -1234.5, '#VALUE!', '#VALUE!', 1234.5, '#VALUE!'] as const
function seed(book: Book, sheet = 'Plan') {
  value(
    value(book.range(sheet + '!A8:H8')).set([
      [
        '=DOLLAR("$1,234.50")',
        '=DOLLAR("-£1,234.50")',
        '=VALUE("$1,234.50")',
        '=VALUE("-£1,234.50")',
        '=DOLLAR("£$1")',
        '=VALUE("££4")',
        '=ABS("$1,234.50")',
        '=ABS("£1")',
      ],
    ]),
  )
}
function read(book: Book, at = 'Plan!A8:H8') {
  return value(value(book.range(at)).read()).cells.map((r) => r.map((c) => c.error ?? c.value))
}
it('N05 reads the imported country for DOLLAR and VALUE and rejects mixed currency marks [cap:FN-DOLLAR] [cap:FN-VALUE] [cap:SH-74]', () => {
  const book = regional(44),
    us = regional(1),
    defaultBook = workbooks.create('Defaults', host())
  try {
    seed(book)
    seed(us)
    seed(defaultBook, 'Sheet1')
    expect(read(defaultBook, 'Sheet1!A8:H8')).toEqual([regular])
    expect(read(us)).toEqual([regular])
    expect(read(book)).toEqual([british])
  } finally {
    book.dispose()
    us.dispose()
    defaultBook.dispose()
  }
})
it('N05 overrides the imported currency for both text conversions through undo, redo and XLS conversion [cap:FN-DOLLAR] [cap:FN-VALUE] [cap:SH-74] [cap:SH-75] [cap:CMD-SPREADSHEET-SET-CALCULATION]', () => {
  const book = regional(1)
  try {
    seed(book)
    value(book.edit([{ edit: 'setCalculation', currencyRegion: 'GB' }]))
    expect(read(book)).toEqual([british])
    value(book.undo())
    expect(read(book)).toEqual([regular])
    value(book.redo())
    expect(read(book)).toEqual([british])
    for (const output of [value(book.exportXls()), value(book.exportOffice())]) {
      const copy = value(workbooks.importOffice(output.bytes, 'Regional.' + output.ending, host()))
      try {
        value(copy.recalculate())
        expect(read(copy)).toEqual([british])
        value(copy.edit([{ edit: 'setCalculation', currencyRegion: 'US' }]))
        expect(read(copy)).toEqual([regular])
      } finally {
        copy.dispose()
      }
    }
  } finally {
    book.dispose()
  }
})
it('N05 converts spilled currency text by region without changing noncurrency values [cap:FN-DOLLAR] [cap:FN-VALUE]', () => {
  const book = regional(44)
  try {
    value(value(book.range('Plan!A10:A13')).set([['£7.75'], ['$9.50'], ['-1.25'], ['£1,23.00']]))
    value(value(book.range('Plan!B10:C10')).set([['=DOLLAR(A10:A13)', '=VALUE(A10:A13)']]))
    expect(read(book, 'Plan!B10:C13')).toEqual([
      ['£7.75', 7.75],
      ['#VALUE!', '#VALUE!'],
      ['-£1.25', -1.25],
      ['#VALUE!', '#VALUE!'],
    ])
    value(book.edit([{ edit: 'setCalculation', currencyRegion: 'US' }]))
    expect(read(book, 'Plan!B10:C13')).toEqual([
      ['#VALUE!', '#VALUE!'],
      ['$9.50', 9.5],
      ['($1.25)', -1.25],
      ['#VALUE!', '#VALUE!'],
    ])
  } finally {
    book.dispose()
  }
})
