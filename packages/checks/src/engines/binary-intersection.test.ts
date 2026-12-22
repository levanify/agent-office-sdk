import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { legacyFixture } from './legacy-fixture.ts'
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
type Form = 'xls' | 'xlsb'
type Shape = 'down' | 'across' | 'outside' | 'wide' | 'one'
function fixture(form: Form, shape: Shape, kind = 0x45) {
  const pkg = form === 'xlsb' ? OfficePackage.open(binaryFixture()) : undefined
  const data = Buffer.from(pkg === undefined ? legacyFixture() : (pkg.bytes('grid/data.bin') ?? []))
  const before = Buffer.from(
    form === 'xls'
      ? [0x25, 0, 0, 0, 0, 0, 0, 2, 192, 0x19, 16, 0, 0]
      : [0x25, 0, 0, 0, 0, 0, 0, 0, 0, 0, 192, 1, 192, 0x19, 16, 0, 0],
  )
  const index = data.indexOf(before)
  if (index < 0) throw Error('Missing original sum')
  const bounds = {
    down: [0, 2, 0, 0],
    across: [4, 4, 1, 4],
    outside: [4, 6, 0, 0],
    wide: [0, 2, 0, 1],
    one: [4, 4, 0, 0],
  } as const
  const [first, last, left, right] = bounds[shape]
  const row = (n: number) => (form === 'xls' ? [n, 0] : [n, 0, 0, 0])
  data.set([kind, ...row(first), ...row(last), left, 192, right, 192, 0x41, 24, 0, 0x12], index)
  pkg?.setBytes('grid/data.bin', data)
  return value(workbooks.importOffice(pkg?.save() ?? data, 'Intervals.' + form, host()))
}
function observed(book: Book, form: Form) {
  const cell = value(value(book.range(form === 'xls' ? 'Plan!D1' : 'Plan!C1')).read()).cells[0]?.[0]
  return cell?.error ?? cell?.value
}
function vertical(form: Form) {
  const book = fixture(form, 'down')
  try {
    expect(observed(book, form)).toBe(form === 'xls' ? 8.75 : 5.75)
    value(book.recalculate())
    expect(observed(book, form)).toBe(3.5)
    value(value(book.range('Plan!A1')).set([[-16]]))
    expect(observed(book, form)).toBe(16)
    value(book.undo())
    expect(observed(book, form)).toBe(3.5)
    const result = []
    for (const output of [value(book.exportOffice()), value(form === 'xls' ? book.exportXls() : book.exportXlsb())]) {
      const copy = value(workbooks.importOffice(output.bytes, 'Intervals.' + output.ending, host()))
      try {
        value(value(copy.range('Plan!A1:A3')).set([[-12], [34], [35]]))
        result.push(observed(copy, form))
      } finally {
        copy.dispose()
      }
    }
    return result
  } finally {
    book.dispose()
  }
}
function horizontal(form: Form, shape: Shape, kind = 0x45) {
  const book = fixture(form, shape, kind)
  try {
    value(value(book.range('Plan!A5:E5')).set([[-91, -92, -93, -94, -95]]))
    value(book.recalculate())
    return observed(book, form)
  } finally {
    book.dispose()
  }
}
it('F02 uses the calling row to scalarize an XLS range after conversion, edit and undo [cap:SH-74] [cap:SH-75]', () => {
  expect(vertical('xls')).toEqual([12, 12])
})
it('F02 uses the calling row to scalarize an XLSB range after conversion, edit and undo [cap:SH-78]', () => {
  expect(vertical('xlsb')).toEqual([12, 12])
})
it('F02 aligns XLS value areas by column, accepts a sole cell and rejects ambiguous intersections [cap:SH-74]', () => {
  expect(horizontal('xls', 'across')).toBe(94)
  expect(horizontal('xls', 'one')).toBe(91)
  expect(horizontal('xls', 'wide')).toBe('#VALUE!')
  expect(horizontal('xls', 'outside')).toBe('#VALUE!')
})
it('F02 aligns XLSB value areas by column, accepts a sole cell and rejects ambiguous intersections [cap:SH-78]', () => {
  expect(horizontal('xlsb', 'across')).toBe(93)
  expect(horizontal('xlsb', 'one')).toBe(91)
  expect(horizontal('xlsb', 'wide')).toBe('#VALUE!')
  expect(horizontal('xlsb', 'outside')).toBe('#VALUE!')
})
it('F02 keeps unhandled reference and array forms cached when the same scalar function would spill [cap:SH-74] [cap:SH-78]', () => {
  for (const kind of [0x25, 0x65]) {
    expect(horizontal('xls', 'across', kind)).toBe(8.75)
    expect(horizontal('xlsb', 'across', kind)).toBe(5.75)
  }
})
