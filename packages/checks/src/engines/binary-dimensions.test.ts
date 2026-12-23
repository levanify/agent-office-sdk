import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage, child, childrenOf, numberAt } from '@office/ooxml'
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
function records(parts: OfficePackage, path: string) {
  const data = Buffer.from(parts.bytes(path) ?? [])
  let offset = 0
  function variable() {
    let n = 0,
      shift = 0
    while (shift <= 21) {
      const b = data.readUInt8(offset++)
      n |= (b & 127) << shift
      if (b < 128) return n
      shift += 7
    }
    throw Error('Unbounded varint')
  }
  const entries: { readonly id: number; readonly body: Buffer }[] = []
  while (offset < data.length) {
    const id = variable(),
      size = variable()
    entries.push({ id, body: data.subarray(offset, offset + size) })
    offset += size
  }
  expect(offset).toBe(data.length)
  return entries
}
function fixture(mode: 'ordinary' | 'height' | 'width' | 'hidden' = 'ordinary') {
  const pkg = OfficePackage.open(binaryFixture())
  const data = Buffer.from(pkg.bytes('grid/data.bin') ?? [])
  const standard = Buffer.alloc(12)
  standard.writeUInt32LE(2764)
  standard.writeUInt16LE(8, 4)
  standard.writeUInt16LE(312, 6)
  const columns = Buffer.alloc(18)
  columns.writeUInt32LE(5)
  columns.writeUInt32LE(8, 4)
  columns.writeUInt32LE(mode === 'width' ? 65536 : 5214, 8)
  columns.writeUInt16LE(mode === 'hidden' ? 3 : 2, 16)
  const first = data.indexOf(Buffer.from([0, 25, 0, 0, 0, 0]))
  if (first < 0) throw Error('Missing first row')
  data.writeUInt16LE(mode === 'height' ? 9000 : 625, first + 10)
  data[first + 13] = 32
  pkg.setBytes(
    'grid/data.bin',
    Buffer.concat([
      data.subarray(0, 3),
      Buffer.from([0xe5, 3, 12]),
      standard,
      Buffer.from([0x86, 3, 0, 0x3c, 18]),
      columns,
      Buffer.from([0x87, 3, 0]),
      data.subarray(3),
    ]),
  )
  return workbooks.importOffice(pkg.save(), 'Layout.xlsb', host())
}
function modern(book: Book) {
  const sheet = OfficePackage.open(value(book.exportOffice()).bytes).xml('xl/worksheets/sheet1.xml')
  const format = child(sheet, 'sheetFormatPr')
  const columns = childrenOf(child(sheet, 'cols'), 'col').map((col) => [
    numberAt(col, 'min'),
    numberAt(col, 'max'),
    Math.round((numberAt(col, 'width') ?? 0) * 256),
  ])
  const rows = childrenOf(child(sheet, 'sheetData'), 'row')
    .filter((r) => numberAt(r, 'ht') !== undefined)
    .map((r) => [numberAt(r, 'r'), numberAt(r, 'ht')])
  return {
    columns,
    rows,
    defaults: [numberAt(format, 'defaultRowHeight'), Math.round((numberAt(format, 'defaultColWidth') ?? 0) * 256)],
  }
}
function measured(bytes: Uint8Array) {
  const entries = records(OfficePackage.open(bytes), 'xl/worksheets/sheet1.bin')
  const headers = entries.filter((r) => r.id === 0)
  const columns = entries
    .filter((r) => r.id === 0x3c)
    .map(({ body }) => [body.readUInt32LE(0) + 1, body.readUInt32LE(4) + 1, body.readUInt32LE(8)])
  const rows = headers.map(({ body }) => [
    body.readUInt32LE(0) + 1,
    body.readUInt16LE(8) / 20,
    body.readUInt32LE(13),
    body.readUInt8(11) & 32,
  ])
  const standard = entries.find((r) => r.id === 0x1e5)?.body
  return { columns, rows, defaults: [standard?.readUInt16LE(6), standard?.readUInt32LE(0)] }
}
it('F02 reads BIFF12 row twips, default geometry and grouped column widths into XLSX and XLSB [cap:SH-78]', () => {
  const book = value(fixture())
  try {
    const xlsx = modern(book)
    expect(xlsx.defaults).toEqual([15.6, 2764])
    expect(xlsx.columns).toEqual([[6, 9, 5214]])
    expect(xlsx.rows).toContainEqual([1, 31.25])
    const binary = measured(value(book.exportXlsb()).bytes)
    expect(binary.defaults).toEqual([312, 2764])
    expect(binary.columns).toEqual(xlsx.columns)
    expect(binary.rows[0]).toEqual([1, 31.25, 1, 32])
  } finally {
    book.dispose()
  }
})
it('F03 rejects dimensions outside BIFF12 limits before import [cap:SH-78]', () => {
  for (const mode of ['height', 'width'] as const) {
    const result = fixture(mode)
    if (!isRefusal(result)) result.dispose()
    expect(result).toHaveProperty('refused', 'invalid')
  }
})
it('F11 retains the hidden-column refusal even when the BIFF12 record also specifies a width [cap:SH-78]', () => {
  const book = value(fixture('hidden'))
  try {
    expect(book.exportXlsb()).toHaveProperty('refused', 'unsupported')
  } finally {
    book.dispose()
  }
})
it('F01 preserves edited and empty row heights and contiguous widths across binary copies and undo [cap:SH-78]', () => {
  const book = workbooks.create('Sparse', host())
  try {
    value(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A2', values: [[2, '=A2*3']] },
        { edit: 'setCells', at: 'Sheet1!A10', values: [[6]] },
        { edit: 'setSize', rows: 'Sheet1!1:2', size: 18.5 },
        { edit: 'setSize', rows: 'Sheet1!6:6', size: 26 },
        { edit: 'setSize', rows: 'Sheet1!70004:70004', size: 33.25 },
        { edit: 'setSize', columns: 'Sheet1!D:F', size: 100 },
        { edit: 'setSize', columns: 'Sheet1!KO:KO', size: 48 },
      ]),
    )
    const source = modern(book)
    expect(source.columns).toHaveLength(2)
    expect(source.rows).toEqual([
      [1, 18.5],
      [2, 18.5],
      [6, 26],
      [70004, 33.25],
    ])
    for (const [copy, place] of [
      ['full', undefined],
      ['numbers', undefined],
      ['full', 'Sheet1'],
    ] as const) {
      const output = value(book.exportXlsb(copy, place))
      const raw = measured(output.bytes)
      expect(raw.columns).toEqual(source.columns)
      expect(raw.rows).toEqual([
        [1, 18.5, 0, 32],
        [2, 18.5, 1, 32],
        [6, 26, 0, 32],
        [10, 15, 1, 0],
        [70004, 33.25, 0, 32],
      ])
      const next = value(workbooks.importOffice(output.bytes, 'Geometry.xlsb', host()))
      try {
        expect(modern(next).rows).toEqual(source.rows)
        expect(modern(next).columns).toEqual(source.columns)
        value(next.edit([{ edit: 'setSize', rows: 'Sheet1!6:6', size: 45 }]))
        expect(modern(next).rows).toContainEqual([6, 45])
        value(next.undo())
        expect(modern(next).rows).toEqual(source.rows)
      } finally {
        next.dispose()
      }
    }
  } finally {
    book.dispose()
  }
})
