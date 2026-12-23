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
type Book = ReturnType<typeof workbooks.create>
function open(bytes: Uint8Array, name = 'Budget.XLS') {
  const result = workbooks.importOffice(bytes, name, host())
  expect(result).not.toHaveProperty('refused')
  return value(result)
}
function row(book: Book) {
  return value(value(book.range('Plan!A1:H1')).read()).cells[0]?.map((c) => c.error ?? c.value)
}
it('F01 imports numeric, boolean, error and continued XLS strings with live SUM and IF through an XLSX edit [cap:SH-74]', () => {
  const book = open(legacyFixture())
  try {
    expect(book.notes.join(' ')).toMatch(/XLS.*format/i)
    value(book.recalculate())
    expect(row(book)).toEqual([3.5, 4, 1.25, 8.75, '=A東京', true, '#DIV/0!', 'Y'])
    value(value(book.range('Plan!B1')).set([[1]]))
    expect(row(book)).toEqual([3.5, 1, 1.25, 5.75, '=A東京', true, '#DIV/0!', 'N'])
    value(book.undo())
    expect(row(book)?.[3]).toBe(8.75)
    value(book.redo())
    const output = value(book.exportOffice())
    expect(output.ending).toBe('xlsx')
    const copy = open(output.bytes, 'Budget.xlsx')
    try {
      expect(row(copy)?.[3]).toBe(5.75)
      value(value(copy.range('Plan!A1')).set([[7]]))
      expect(row(copy)).toEqual([7, 1, 1.25, 9.25, '=A東京', true, '#DIV/0!', 'Y'])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F01 follows a compact XLS workbook in the mini stream and recomputes its answers [cap:SH-74]', () => {
  const book = open(legacyFixture('mini'))
  try {
    value(value(book.range('Plan!C1')).set([[0]]))
    expect(row(book)).toEqual([3.5, 4, 0, 7.5, '=A東京', true, '#DIV/0!', 'N'])
  } finally {
    book.dispose()
  }
})
it('F06 reports an unsupported external XLS name token and keeps its cache without a live source [cap:SH-74]', () => {
  const book = open(legacyFixture('unsupported'))
  try {
    expect(book.notes.join(' ')).toMatch(/0x39.*cached/i)
    value(value(book.range('Plan!C1')).set([[0]]))
    value(book.recalculate())
    expect(row(book)).toEqual([3.5, 4, 0, 8.75, '=A東京', true, '#DIV/0!', 'Y'])
  } finally {
    book.dispose()
  }
})
it('F04 explains encrypted, protected and earlier XLS input separately [cap:SH-74]', () => {
  for (const [mode, why] of [
    ['encrypted', /encrypt/i],
    ['protected', /protect/i],
    ['earlier', /BIFF8|97/],
  ] as const) {
    const result = workbooks.importOffice(legacyFixture(mode), 'Old.xls', host())
    expect(result).toHaveProperty('refused', 'invalid')
    expect(result).toHaveProperty('message', expect.stringMatching(why))
  }
})
it('F03 stops incomplete, cyclic and out-of-grid XLS conversion before returning a session [cap:SH-74]', () => {
  for (const mode of ['truncated', 'cycle', 'oversized'] as const) {
    const result = workbooks.importOffice(legacyFixture(mode), 'Old.xls', host())
    expect(result).toHaveProperty('refused', 'invalid')
    expect(result).toHaveProperty('message', expect.stringMatching(/XLS/i))
  }
})
