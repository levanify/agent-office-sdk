import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { binaryFixture } from './binary-fixture.ts'

function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-23T11:00:00.000Z',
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
function resized(standard: number, rowFlags: number) {
  const pkg = OfficePackage.open(binaryFixture())
  const data = Buffer.from(pkg.bytes('grid/data.bin') ?? [])
  const format = Buffer.alloc(12)
  format.writeUInt32LE(0xffffffff)
  format.writeUInt16LE(8, 4)
  format.writeUInt16LE(standard, 6)
  const first = data.indexOf(Buffer.from([0, 25, 0, 0, 0, 0]))
  if (first < 0) throw Error('Missing first row')
  data.writeUInt16LE(625, first + 10)
  data[first + 13] = rowFlags
  pkg.setBytes(
    'grid/data.bin',
    Buffer.concat([data.subarray(0, 3), Buffer.from([0xe5, 3, 12]), format, data.subarray(3)]),
  )
  return value(workbooks.importOffice(pkg.save(), 'Heights.xlsb', host()))
}
function body(bytes: Uint8Array, wanted: number) {
  const data = Buffer.from(OfficePackage.open(bytes).bytes('xl/worksheets/sheet1.bin') ?? [])
  let at = 0
  const variable = () => {
    let n = 0,
      shift = 0,
      byte = 128
    while (byte >= 128 && shift <= 21) {
      byte = data.readUInt8(at++)
      n |= (byte & 127) << shift
      shift += 7
    }
    return n
  }
  while (at < data.length) {
    const id = variable(),
      size = variable()
    if (id === wanted) return data.subarray(at, at + size)
    at += size
  }
  throw Error('Missing record ' + wanted)
}
it('F02 marks a changed XLSB default height as set by hand and leaves the usual height unmarked [cap:SH-78]', () => {
  for (const [standard, mark] of [
    [312, 1],
    [300, 0],
  ] as const) {
    const book = resized(standard, 32)
    try {
      const format = body(value(book.exportXlsb()).bytes, 0x1e5)
      expect([format.readUInt16LE(6), format.readUInt16LE(8)]).toEqual([standard, mark])
    } finally {
      book.dispose()
    }
  }
})
it('F01 declares the XLSB used range from stored cells and not from resized empty rows [cap:SH-78]', () => {
  const book = workbooks.create('Range', host())
  try {
    value(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A2', values: [[2, 3]] },
        { edit: 'setSize', rows: 'Sheet1!9000:9000', size: 26 },
      ]),
    )
    const range = body(value(book.exportXlsb()).bytes, 0x94)
    expect([0, 4, 8, 12].map((at) => range.readUInt32LE(at))).toEqual([0, 1, 0, 1])
  } finally {
    book.dispose()
  }
})
it('F11 refuses an XLSB copy of a hidden row that also records a height [cap:SH-78]', () => {
  const book = resized(300, 48)
  try {
    expect(book.exportXlsb()).toHaveProperty('refused', 'unsupported')
  } finally {
    book.dispose()
  }
})
