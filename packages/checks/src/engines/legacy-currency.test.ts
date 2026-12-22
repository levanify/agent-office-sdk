import { isRefusal, type Refusal } from '@office/core'
import { child, numberAt, OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { legacyFixture } from './legacy-fixture.ts'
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
const read = (book: Book, sheet = 'Plan') =>
  value(value(book.range(sheet + '!A3:C3')).read()).cells[0]?.map((c) => c.value)
function put(book: Book, sheet = 'Plan') {
  value(
    book.edit([{ edit: 'setCells', at: sheet + '!A3', values: [['=DOLLAR(1234.5)', '=DOLLAR(-6.25)', '=A3&" "&B3']] }]),
  )
}
const uk = ['£1,234.50', '-£6.25', '£1,234.50 -£6.25']
const us = ['$1,234.50', '($6.25)', '$1,234.50 ($6.25)']
it('N05 uses the current XLS country and carries both DOLLAR signs and engine identity into XLSX [cap:SH-74] [cap:FN-DOLLAR]', () => {
  const book = regional(44)
  try {
    put(book)
    expect(read(book)).toEqual(uk)
    const converted = value(book.exportOffice())
    const tree = OfficePackage.open(converted.bytes).xml('xl/workbook.xml')
    expect(numberAt(child(tree, 'calcPr'), 'calcId')).toBe(152511)
    const copy = value(workbooks.importOffice(converted.bytes, 'Prices.xlsx', host()))
    try {
      value(copy.recalculate())
      expect(read(copy)).toEqual(uk)
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('N05 writes explicit DOLLAR region changes and undoes them with the same dependent formulas [cap:FN-DOLLAR] [cap:SH-75] [cap:CMD-SPREADSHEET-SET-CALCULATION]', () => {
  const book = regional(1, 125725)
  try {
    put(book)
    expect(read(book)).toEqual(us)
    const result = book.edit([{ edit: 'setCalculation', currencyRegion: 'GB' }])
    expect(result).not.toHaveProperty('refused')
    expect(read(book)).toEqual(uk)
    value(book.undo())
    expect(read(book)).toEqual(us)
    value(book.redo())
    expect(read(book)).toEqual(uk)
    const binary = value(book.exportXls())
    const data = Buffer.from(streamsIn(binary.bytes)?.get('Workbook') ?? [])
    expect(data.includes(Buffer.from([0x8c, 0, 4, 0, 1, 0, 44, 0]))).toBe(true)
    const copy = value(workbooks.importOffice(binary.bytes, 'Rates.xls', host()))
    try {
      value(copy.recalculate())
      expect(read(copy)).toEqual(uk)
      value(copy.edit([{ edit: 'setCalculation', currencyRegion: 'US' }]))
      expect(read(copy)).toEqual(us)
      const tree = OfficePackage.open(value(copy.exportOffice()).bytes).xml('xl/workbook.xml')
      expect(numberAt(child(tree, 'calcPr'), 'calcId')).toBe(125725)
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('N05 keeps default DOLLAR signs and reports unsupported XLS currency regions [cap:SH-74] [cap:FN-DOLLAR]', () => {
  const book = workbooks.create('Default', host()),
    other = regional(49, 977461)
  try {
    put(book, 'Sheet1')
    expect(read(book, 'Sheet1')).toEqual(us)
    put(other)
    expect(read(other)).toEqual(us)
    expect(other.notes.join(' ')).toMatch(/DOLLAR.*US/)
  } finally {
    book.dispose()
    other.dispose()
  }
})
