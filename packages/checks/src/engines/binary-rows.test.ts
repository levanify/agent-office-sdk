import { isRefusal } from '@office/core'
import { childrenOf, child, OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { binaryFixture } from './binary-fixture.ts'

const sheet = 'grid/data.bin'
const host = () => ({
  context: () => ({
    now: '2026-12-20T11:00:00.000Z',
    author: 'owner',
    ids: { next: () => 'row' },
    linked: () => undefined,
    upload: () => undefined,
  }),
})
function changed(change: (data: Buffer) => Buffer) {
  const zip = OfficePackage.open(binaryFixture()),
    data = zip.bytes(sheet)
  if (data === undefined) throw Error('Missing worksheet')
  zip.setBytes(sheet, change(Buffer.from(data)))
  return workbooks.importOffice(zip.save(), 'Rows.xlsb', host())
}
function rowAt(data: Buffer, row: number): number {
  const header = Buffer.alloc(10)
  header.writeUInt8(25, 1)
  header.writeUInt32LE(row, 2)
  const at = data.indexOf(header)
  if (at < 0) throw Error('Missing row ' + row)
  return at + 2
}
it('F03 refuses XLSB rows that repeat or run backwards instead of overwriting earlier cells [cap:SH-78]', () => {
  for (const [row, becomes] of [
    [70000, 1],
    [70000, 2],
    [1, 0],
  ] as const) {
    const result = changed((data) => {
      data.writeUInt32LE(becomes, rowAt(data, row))
      return data
    })
    expect(result).toHaveProperty('refused', 'invalid')
    expect(result).toHaveProperty('message', expect.stringMatching(/row order/i))
  }
})
it('F02 keeps XLSB rows and columns hidden when it saves them as XLSX [cap:SH-78]', () => {
  const book = changed((data) => {
    const flags = rowAt(data, 1) + 11,
      cells = data.indexOf(Buffer.from([0x91, 1, 0])),
      column = Buffer.from([0x3c, 18, 1, 0, 0, 0, 1, 0, 0, 0, 0, 9, 0, 0, 0, 0, 0, 0, 1, 0])
    data.writeUInt8(data.readUInt8(flags) | 16, flags)
    return Buffer.concat([data.subarray(0, cells), column, data.subarray(cells)])
  })
  if (isRefusal(book)) throw Error(book.message)
  try {
    const file = book.exportOffice()
    if (isRefusal(file)) throw Error(file.message)
    const page = OfficePackage.open(file.bytes).xml('xl/worksheets/sheet1.xml'),
      hidden = (list: string, item: string, at: string) =>
        childrenOf(child(page, list), item).flatMap((e) => (e.attributes['hidden'] === '1' ? [e.attributes[at]] : []))
    expect(hidden('sheetData', 'row', 'r')).toEqual(['2'])
    expect(hidden('cols', 'col', 'min')).toEqual(['2'])
  } finally {
    book.dispose()
  }
})
