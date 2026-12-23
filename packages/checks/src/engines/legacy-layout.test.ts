import { isRefusal, type Refusal } from '@office/core'
import { attribute, child, childrenOf, OfficePackage } from '@office/ooxml'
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
function words(...values: readonly number[]) {
  const data = Buffer.alloc(values.length * 2)
  for (const [i, n] of values.entries()) data.writeUInt16LE(n, i * 2)
  return data
}
function append(...records: readonly Buffer[]) {
  const bytes = legacyFixture()
  const start = 1536
  let eofs = 0
  for (let at = start; at < bytes.length - 4;) {
    const type = bytes.readUInt16LE(at)
    if (type === 10 && ++eofs === 2) {
      Buffer.concat([...records, words(10, 0)]).copy(bytes, at)
      return bytes
    }
    at += 4 + bytes.readUInt16LE(at + 2)
  }
  throw Error('Missing worksheet fixture')
}
function linked(row: number, answer: number) {
  const cache = Buffer.alloc(8)
  cache.writeDoubleLE(answer)
  return Buffer.concat([words(6, 27, row, 1, 0), cache, words(8, 0, 0, 5), Buffer.from([1]), words(1, 1)])
}
function shared(lastRow: number) {
  const tokens = Buffer.from([0x2d, 255, 255, 0, 0, 0, 128, 255, 192, 0x19, 0x10, 0, 0, 0x4c, 0, 0, 1, 0, 3])
  return append(
    words(0x27e, 10, 1, 0, 0, 10, 0),
    linked(1, 9.5),
    words(0x4bc, 10 + tokens.length, 1, lastRow, 0x101, 0x200, tokens.length),
    tokens,
    words(0x27e, 10, 2, 0, 0, 14, 0),
    linked(2, 9),
  )
}
it('F02 preserves relative and absolute components in shared XLS expression groups without filling blank rows [cap:SH-74]', () => {
  const book = value(workbooks.importOffice(shared(3), 'Grouped.xls', host()))
  try {
    const range = value(book.range('Plan!B2:B4'))
    const rows = () => value(range.read()).cells.map((row) => (row[0]?.state === 'empty' ? null : row[0]?.value))
    expect(rows()).toEqual([9.5, 9, null])
    value(value(book.range('Plan!A2')).set([[9]]))
    expect(rows()).toEqual([16.5, 16, null])
    value(value(book.range('Plan!B1')).set([[3]]))
    expect(rows()).toEqual([15.5, 15, null])
    value(book.undo())
    expect(rows()).toEqual([16.5, 16, null])
    const copy = value(workbooks.importOffice(value(book.exportOffice()).bytes, 'Grouped.xlsx', host()))
    try {
      value(value(copy.range('Plan!A3')).set([[1]]))
      expect(value(value(copy.range('Plan!B2:B3')).read()).cells.map((row) => row[0]?.value)).toEqual([16.5, 14])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F01 carries hidden rows, columns and empty axes into XLSX without allowing a flattened legacy copy [cap:SH-74]', () => {
  const bytes = append(
    words(0x208, 16, 0, 0, 8, 255, 0, 0, 0x20, 0),
    words(0x208, 16, 7, 0, 0, 255, 0, 0, 0x20, 0),
    words(0x7d, 12, 4, 5, 2048, 0, 1, 0),
  )
  const book = value(workbooks.importOffice(bytes, 'Hidden.xls', host()))
  try {
    const sheet = OfficePackage.open(value(book.exportOffice()).bytes).xml('xl/worksheets/sheet1.xml')
    const rows = childrenOf(child(sheet, 'sheetData'), 'row')
      .filter((r) => attribute(r, 'hidden') === '1')
      .map((r) => attribute(r, 'r'))
    expect(rows).toEqual(['1', '8'])
    const columns = childrenOf(child(sheet, 'cols'), 'col').filter((c) => attribute(c, 'hidden') === '1')
    expect(columns.map((c) => attribute(c, 'min'))[0]).toBe('5')
    expect(columns.map((c) => attribute(c, 'max')).at(-1)).toBe('6')
    expect(book.exportXls()).toHaveProperty('refused', 'unsupported')
  } finally {
    book.dispose()
  }
})
it('F03 refuses broken XLS shared groups and default-hidden or out-of-range axes [cap:SH-74]', () => {
  for (const bytes of [shared(1), append(words(0x225, 4, 2, 255)), append(words(0x7d, 12, 4, 256, 2048, 0, 1, 0))])
    expect(workbooks.importOffice(bytes, 'Invalid.xls', host())).toHaveProperty('refused', 'invalid')
})
