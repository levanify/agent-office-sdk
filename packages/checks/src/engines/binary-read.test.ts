import { isRefusal, type Refusal } from '@office/core'
import { attribute, child, childrenOf, OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { binaryFixture } from './binary-fixture.ts'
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
type Book = ReturnType<typeof workbooks.create>
function open(mode: 'ordinary' | 'unsupported' = 'ordinary') {
  const result = workbooks.importOffice(binaryFixture(mode), 'Budget.XLSB', host())
  expect(result).not.toHaveProperty('refused')
  return value(result)
}
function read(book: Book, address: string) {
  return value(value(book.range('Plan!' + address)).read()).cells.flatMap((row) => row.map((c) => c.error ?? c.value))
}
it('F01 converts BIFF12 shared and inline text, mixed results, number formats and the 1904 date system [cap:SH-78]', () => {
  const book = open()
  try {
    expect(book.notes.join(' ')).toMatch(/XLSB.*format/i)
    expect(read(book, 'A1:J1')).toEqual([
      3.5,
      2.25,
      5.75,
      '=東京' + 'A'.repeat(100),
      'おはよう',
      '#DIV/0!',
      true,
      1,
      'CA',
      false,
    ])
    value(book.recalculate())
    expect(read(book, 'I1:J1')).toEqual(['CA', false])
    value(value(book.range('Plan!A1')).set([[1]]))
    expect(read(book, 'C1')).toEqual([3.25])
    expect(read(book, 'J1')).toEqual([true])
    const xlsx = value(book.exportOffice())
    const zip = OfficePackage.open(xlsx.bytes)
    expect(attribute(child(zip.xml('xl/workbook.xml'), 'workbookPr'), 'date1904')).toBe('1')
    expect(
      childrenOf(child(zip.xml('xl/styles.xml'), 'numFmts'), 'numFmt').map((f) => attribute(f, 'formatCode')),
    ).toContain('yyyy-mm-dd')
    const copy = value(workbooks.importOffice(xlsx.bytes, 'Budget.xlsx', host()))
    try {
      value(value(copy.range('Plan!B1')).set([[7]]))
      expect(read(copy, 'C1')).toEqual([8])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F02 edits BIFF12 shared expressions and references beyond the BIFF8 grid without losing dimensions [cap:SH-78]', () => {
  const book = open()
  try {
    expect(read(book, 'B2:B3')).toEqual([16, 18])
    value(value(book.range('Plan!A2:A3')).set([[5], [6]]))
    expect(read(book, 'B2:B3')).toEqual([10, 12])
    value(book.undo())
    expect(read(book, 'B2:B3')).toEqual([16, 18])
    value(book.redo())
    expect(read(book, 'B2:B3')).toEqual([10, 12])
    value(value(book.range('Plan!KO70001')).set([[13]]))
    expect(read(book, 'KP70001')).toEqual([13])
  } finally {
    book.dispose()
  }
})
it('F06 discloses frozen XLSB references and retains their cache on an edit [cap:SH-78]', () => {
  const book = open('unsupported')
  try {
    expect(book.notes.join(' ')).toMatch(/0x39.*cached/i)
    value(value(book.range('Plan!A1')).set([[99]]))
    value(book.recalculate())
    expect(read(book, 'C1')).toEqual([5.75])
  } finally {
    book.dispose()
  }
})
it('F03 rejects invalid BIFF12 cells, dimensions, groups, relationships, text indices and record lengths [cap:SH-78]', () => {
  for (const mode of ['duplicate', 'outside', 'group', 'wrong', 'missing', 'truncated'] as const) {
    const result = workbooks.importOffice(binaryFixture(mode), 'Broken.xlsb', host())
    expect(result).toHaveProperty('refused', 'invalid')
    expect(result).toHaveProperty('message', expect.stringMatching(/BIFF12|invalid|truncated/i))
  }
})
it('F04 refuses protected binary worksheets instead of stripping their locks [cap:SH-78]', () => {
  const result = workbooks.importOffice(binaryFixture('protected'), 'Guarded.xlsb', host())
  expect(result).toHaveProperty('refused', 'invalid')
  expect(result).toHaveProperty('message', expect.stringMatching(/protect|unsupported/i))
})
