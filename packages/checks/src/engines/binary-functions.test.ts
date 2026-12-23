import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { streamsIn } from './old-workbook.ts'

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
const formulas = [
  'SINH(A1)',
  'COSH(A1)',
  'TANH(A1)',
  'ASINH(A1)',
  'ACOSH(A2)',
  'ATANH(A1/10)',
  'ISREF(A1)',
  'ERROR.TYPE(1/0)',
  'POISSON(A1,2,TRUE)',
  'SUMXMY2(A1:A3,B1:B3)',
  'SUMX2MY2(A1:A3,B1:B3)',
  'SUMX2PY2(A1:A3,B1:B3)',
  'INTERCEPT(B1:B3,A1:A3)',
  'SLOPE(B1:B3,A1:A3)',
  'PERCENTILE(A1:A3,0.5)',
  'IPMT(0.1,A1,3,100)',
  'PPMT(0.1,A1,3,100)',
  'RANK(A1,A1:A3)',
  'DAYS360(DATE(2025,1,1),DATE(2025,2,A1))',
  'DEVSQ(A1:A3)',
  'AVERAGEA(A1:A3)',
  'MAXA(A1:A3)',
  'MINA(A1:A3)',
] as const
function send(extension: 'xls' | 'xlsb') {
  const book = workbooks.create('Curve', host())
  try {
    value(
      value(book.range('Sheet1!A1:B3')).set([
        [1, 2],
        [2, 4],
        [3, 6],
      ]),
    )
    value(value(book.range('Sheet1!A5:W5')).set([formulas.map((f) => '=' + f)]))
    return value(extension === 'xls' ? book.exportXls() : book.exportXlsb()).bytes
  } finally {
    book.dispose()
  }
}
function row(book: Book) {
  return value(value(book.range('Sheet1!A5:W5')).read()).cells[0] ?? []
}
function editable(book: Book) {
  expect(
    row(book)
      .map((cell) => cell.formula?.match(/[A-Z0-9.]+(?=\()/)?.[0])
      .filter(Boolean),
  ).toEqual(formulas.map((name) => name.split('(')[0]))
  const values = () => row(book).map((c) => c.error ?? c.value)
  value(book.recalculate())
  const before = values()
  expect(before.slice(6, 8)).toEqual([true, 2])
  expect(before.slice(9, 15)).toEqual([14, -42, 70, 0, 2, 2])
  expect(before.slice(17)).toEqual([3, 30, 2, 2, 3, 1])
  expect(before.every((v) => typeof v === 'boolean' || typeof v === 'number')).toBe(true)
  value(value(book.range('Sheet1!A1')).set([[4]]))
  const after = values()
  expect(after[9]).toBe(17)
  expect(after[14]).toBe(3)
  expect(after.slice(17)).toEqual([1, 33, 2, 3, 4, 2])
  value(book.undo())
  expect(values()).toEqual(before)
}
function reopen(extension: 'xls' | 'xlsb') {
  const book = value(workbooks.importOffice(send(extension), 'Curve.' + extension, host()))
  try {
    editable(book)
    const modern = value(workbooks.importOffice(value(book.exportOffice()).bytes, 'Curve.xlsx', host()))
    try {
      editable(modern)
      return row(modern)[15]?.value
    } finally {
      modern.dispose()
    }
  } finally {
    book.dispose()
  }
}
it('F02 recalculates paired sums, ranks, interest and scalar functions from XLS through XLSX [cap:SH-74] [cap:SH-75]', () => {
  expect(reopen('xls')).toBe(-10)
})
it('F02 recalculates paired sums, ranks, interest and scalar functions from XLSB through XLSX [cap:SH-78]', () => {
  expect(reopen('xlsb')).toBe(-10)
})
function operands(sheet: Buffer, binary: boolean) {
  const row = binary ? [0, 0, 0, 0] : [0, 0]
  const last = binary ? [2, 0, 0, 0] : [2, 0]
  const area = [...row, ...last, 0, 192, 0, 192]
  const cell = [...row, 0, 192]
  const includes = (...bytes: readonly number[]) => sheet.includes(Buffer.from(bytes))
  expect(includes(0x44, ...cell, 0x41, 229, 0)).toBe(true)
  expect(includes(0x24, ...cell, 0x41, 105, 0)).toBe(true)
  expect(includes(0x25, ...area, 0x42, 1, 105, 1)).toBe(true)
  expect(includes(0x44, ...cell, 0x25, ...area, 0x42, 2, 216, 0)).toBe(true)
  for (const id of [303, 304, 305]) {
    expect(includes(0x65, ...area, 0x65, ...row, ...last, 1, 192, 1, 192, 0x41, id - 256, 1)).toBe(true)
  }
  for (const id of [311, 315]) {
    expect(includes(0x65, ...row, ...last, 1, 192, 1, 192, 0x65, ...area, 0x41, id - 256, 1)).toBe(true)
  }
  return includes(0x42, 4, 168, 0)
}
it('F01 writes BIFF8 function numbers and distinguishes scalar, reference and matrix operands [cap:SH-75]', () => {
  expect(operands(Buffer.from(streamsIn(send('xls'))?.get('Workbook') ?? []), false)).toBe(true)
})
it('F01 writes BIFF12 function numbers and distinguishes scalar, reference and matrix operands [cap:SH-78]', () => {
  expect(operands(Buffer.from(OfficePackage.open(send('xlsb')).bytes('xl/worksheets/sheet1.bin') ?? []), true)).toBe(
    true,
  )
})
