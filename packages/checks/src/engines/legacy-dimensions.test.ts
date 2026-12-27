import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { given, lineHost, measuredBook, modernLines, opened, type LineBook } from './copied-lines.ts'
import { legacyFixture } from './legacy-fixture.ts'
import { streamsIn } from './old-workbook.ts'

function words(...values: readonly number[]) {
  const data = Buffer.alloc(values.length * 2)
  for (const [i, n] of values.entries()) data.writeUInt16LE(n, i * 2)
  return data
}
function sheetRecords(bytes: Uint8Array) {
  const data = Buffer.from(streamsIn(bytes)?.get('Workbook') ?? [])
  const found: { readonly id: number; readonly body: Buffer }[] = []
  let sheets = 0
  for (let at = 0; at + 4 <= data.length;) {
    const id = data.readUInt16LE(at),
      size = data.readUInt16LE(at + 2),
      body = data.subarray(at + 4, at + 4 + size)
    if (id === 0x809) sheets++
    if (sheets === 2) found.push({ id, body })
    at += 4 + size
  }
  return found
}
const wordsOf = (body: Buffer | undefined) =>
  body === undefined ? undefined : Array.from({ length: body.length / 2 }, (_, i) => body.readUInt16LE(i * 2))
function raw(book: LineBook) {
  const entries = sheetRecords(given(book.exportXls()).bytes)
  const one = (id: number) => wordsOf(entries.find((entry) => entry.id === id)?.body)
  return {
    rows: entries
      .filter((entry) => entry.id === 0x208)
      .map(({ body }) => [body.readUInt16LE(0) + 1, body.readUInt16LE(6) / 20, body.readUInt16LE(12) & 0xff]),
    columns: entries
      .filter((entry) => entry.id === 0x7d)
      .map(({ body }) => [body.readUInt16LE(0) + 1, body.readUInt16LE(2) + 1, body.readUInt16LE(8)]),
    height: one(0x225),
    levels: one(0x80)?.slice(2),
    summary: (one(0x81)?.[0] ?? 0) & 0xc0,
    order: entries.map((entry) => entry.id),
  }
}
function withRecords(...records: readonly Buffer[]) {
  const bytes = legacyFixture()
  let eofs = 0
  for (let at = 1536; at < bytes.length - 4;) {
    const type = bytes.readUInt16LE(at)
    if (type === 10 && ++eofs === 2) {
      Buffer.concat([...records, words(10, 0)]).copy(bytes, at)
      return bytes
    }
    at += 4 + bytes.readUInt16LE(at + 2)
  }
  throw Error('Missing worksheet fixture')
}
const row = (at: number, height: number, flags: number) => words(0x208, 16, at, 0, 0, height, 0, 0, 0x100 | flags, 15)
const columns = (first: number, last: number, width: number, flags: number) =>
  words(0x7d, 12, first, last, width, 15, flags, 0)
const line = { height: undefined, chosen: false, level: 0, hidden: false, folded: false }

it('F01 writes sizes and groups to XLS and restores them after conversion, editing and undo [cap:SH-78]', () => {
  const book = workbooks.create('Sizes', lineHost())
  try {
    given(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[1, 2, 3], [4], [5], [6], ['=SUM(A1:A4)']] },
        { edit: 'setGroup', rows: 'Sheet1!2:4', level: 1 },
        { edit: 'setGroup', rows: 'Sheet1!3:3', level: 2 },
        { edit: 'setSize', rows: 'Sheet1!4:4', size: 24 },
        { edit: 'setSize', rows: 'Sheet1!400:400', size: 33.25 },
        { edit: 'setSize', columns: 'Sheet1!D:F', size: 100 },
        { edit: 'setGroup', columns: 'Sheet1!B:C', level: 3 },
      ]),
    )
    const source = modernLines(book),
      written = raw(book)
    expect(written.rows).toEqual([
      [1, 15, 0],
      [2, 15, 1],
      [3, 15, 2],
      [4, 24, 65],
      [5, 15, 0],
      [400, 33.25, 64],
    ])
    expect(written.columns).toEqual([
      [2, 3, 0x300],
      [4, 6, 2],
    ])
    expect(written.height).toEqual([1, 300])
    expect(written.levels).toEqual([3, 4])
    expect(written.summary).toBe(0xc0)
    const places = [0x80, 0x225, 0x81, 0x55, 0x7d, 0x200, 0x208, 0x203, 0x23e, 10].map((id) =>
      written.order.indexOf(id),
    )
    expect(places.every((at) => at >= 0)).toBe(true)
    expect(places).toEqual(places.toSorted((a, b) => a - b))
    for (const [copy, sheet] of [
      ['full', undefined],
      ['numbers', undefined],
      ['full', 'Sheet1'],
    ] as const) {
      const next = opened(given(book.exportXls(copy, sheet)).bytes, 'Sizes.xls')
      try {
        expect(modernLines(next)).toEqual(source)
        given(next.edit([{ edit: 'setSize', rows: 'Sheet1!4:4', size: 45 }]))
        expect(modernLines(next).rows).toContainEqual({ ...line, at: 4, height: 45, chosen: true, level: 1 })
        given(next.undo())
        expect(modernLines(next)).toEqual(source)
      } finally {
        next.dispose()
      }
    }
  } finally {
    book.dispose()
  }
})
it('F02 reads default, chosen and measured XLS sizes with their groups into XLSX and back [cap:SH-78]', () => {
  const book = opened(
    withRecords(
      words(0x80, 8, 0, 0, 3, 2),
      words(0x225, 4, 1, 312),
      words(0x81, 2, 0x401),
      words(0x55, 2, 12),
      columns(1, 1, 5214, 0x102),
      columns(2, 3, 2764, 0),
      row(0, 500, 64),
      row(1, 640, 1),
      row(2, 312, 2),
      row(9, 312, 0),
      words(0x99, 2, 2764),
    ),
    'Sizes.xls',
  )
  try {
    const source = modernLines(book)
    expect(source.standard).toEqual([15.6, 2764])
    expect(source.columns).toEqual([{ from: 2, to: 2, units: 5214, level: 1, hidden: false, folded: false }])
    expect(source.rows).toEqual([
      { ...line, at: 1, height: 25, chosen: true },
      { ...line, at: 2, height: 32, level: 1 },
      { ...line, at: 3, level: 2 },
    ])
    expect(source.levels).toEqual([2, 1])
    expect(source.before).toEqual([true, true])
    const written = raw(book)
    expect(written.height).toEqual([1, 312])
    expect(written.summary).toBe(0)
    expect(written.rows).toEqual([
      [1, 25, 64],
      [2, 32, 1],
      [3, 15.6, 2],
    ])
    const again = opened(given(book.exportXls()).bytes, 'Again.xls')
    try {
      expect(modernLines(again)).toEqual(source)
    } finally {
      again.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F02 reads a default XLS column width given in whole characters [cap:SH-78]', () => {
  const book = opened(withRecords(words(0x55, 2, 12)), 'Characters.xls')
  try {
    expect(modernLines(book).standard[1]).toBe(3511)
  } finally {
    book.dispose()
  }
})
it('F02 opens a folded XLS group so that its rows show again [cap:SH-78]', () => {
  const book = opened(withRecords(row(1, 300, 33), row(2, 300, 33), row(3, 300, 16)), 'Folded.xls')
  try {
    expect(modernLines(book).rows.map((r) => [r.at, r.level, r.hidden, r.folded])).toEqual([
      [2, 1, true, false],
      [3, 1, true, false],
      [4, 0, false, true],
    ])
    expect(book.exportXls()).toHaveProperty('refused', 'unsupported')
    given(book.edit([{ edit: 'setGroup', rows: 'Plan!2:3', closed: false }]))
    expect(modernLines(book).rows.map((r) => [r.at, r.level, r.hidden, r.folded])).toEqual([
      [2, 1, false, false],
      [3, 1, false, false],
      [4, 0, false, false],
    ])
    expect(book.exportXls()).not.toHaveProperty('refused')
  } finally {
    book.dispose()
  }
})
it('F04 keeps measured heights unmarked and names sizes beyond the XLS grid [cap:SH-78]', () => {
  const book = opened(measuredBook('<row r="2" ht="30"'), 'Measured.xlsx')
  try {
    expect(raw(book).rows[1]).toEqual([2, 30, 0])
    expect(given(book.exportXls()).notes?.join(' ')).not.toMatch(/65,536/)
    given(
      book.edit([
        { edit: 'setSize', rows: 'Sheet1!70000:70000', size: 20 },
        { edit: 'setSize', columns: 'Sheet1!IU:IZ', size: 100 },
      ]),
    )
    const written = raw(book)
    expect(written.rows.map(([at]) => at)).toEqual([1, 2, 3])
    expect(written.columns).toEqual([[255, 256, 2]])
    expect(given(book.exportXls()).notes?.join(' ')).toMatch(/row 65,536 and column 256/)
  } finally {
    book.dispose()
  }
})
it('F03 opens an XLS row that is higher than Excel shows at the highest size and says so [cap:SH-78]', () => {
  const book = opened(withRecords(row(1, 13065, 64)), 'Tall.xls')
  try {
    expect(modernLines(book).rows).toEqual([{ ...line, at: 2, height: 409.5, chosen: true }])
    expect(book.notes.join(' ')).toMatch(/409\.5 points/)
    expect(raw(book).rows[1]).toEqual([2, 409.5, 64])
  } finally {
    book.dispose()
  }
})
it('F03 rejects XLS row records and default heights outside the limits of the format [cap:SH-78]', () => {
  for (const wrong of [words(0x225, 4, 1, 8200), words(0x225, 2, 0), words(0x208, 4, 1, 0)])
    expect(workbooks.importOffice(withRecords(wrong), 'Invalid.xls', lineHost())).toHaveProperty('refused', 'invalid')
})
