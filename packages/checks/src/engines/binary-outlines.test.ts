import { bytesOfText, OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { given, lineHost, measuredBook, modernLines, opened, type LineBook } from './copied-lines.ts'

const place = 'xl/worksheets/sheet1.bin'
function parts(data: Buffer) {
  let at = 0
  function variable() {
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
  const entries: { readonly id: number; readonly body: Buffer }[] = []
  while (at < data.length) {
    const id = variable(),
      size = variable()
    entries.push({ id, body: data.subarray(at, at + size) })
    at += size
  }
  return entries
}
const bytesOf = (file: OfficePackage) => Buffer.from(file.bytes(place) ?? [])
function raw(book: LineBook) {
  const entries = parts(bytesOf(OfficePackage.open(given(book.exportXlsb()).bytes)))
  const format = entries.find((entry) => entry.id === 0x1e5)?.body,
    view = entries.find((entry) => entry.id === 0x93)?.body
  return {
    rows: entries
      .filter((entry) => entry.id === 0)
      .map(({ body }) => [body.readUInt32LE(0) + 1, body.readUInt16LE(8) / 20, body.readUInt8(11)]),
    columns: entries
      .filter((entry) => entry.id === 0x3c)
      .map(({ body }) => [body.readUInt32LE(0) + 1, body.readUInt32LE(4) + 1, body.readUInt16LE(16)]),
    levels: [format?.readUInt8(10), format?.readUInt8(11)],
    summary: (view?.readUInt8(0) ?? 0xc0) & 0xc0,
  }
}
function grouped() {
  const book = workbooks.create('Groups', lineHost())
  given(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [[1, 2, 3], [4], [5], [6], ['=SUM(A1:A4)']] },
      { edit: 'setGroup', rows: 'Sheet1!2:4', level: 1 },
      { edit: 'setGroup', rows: 'Sheet1!3:3', level: 2 },
      { edit: 'setSize', rows: 'Sheet1!4:4', size: 24 },
      { edit: 'setGroup', columns: 'Sheet1!B:C', level: 3 },
      { edit: 'setGroup', columns: 'Sheet1!H:H', level: 1 },
    ]),
  )
  return book
}
function folded() {
  const book = grouped()
  try {
    const file = OfficePackage.open(given(book.exportXlsb()).bytes),
      data = bytesOf(file)
    for (const { id, body } of parts(data)) {
      if (id === 0) {
        const row = body.readUInt32LE(0) + 1
        if (row >= 2 && row <= 4) body[11] = body.readUInt8(11) | 16
        if (row === 5) body[11] = body.readUInt8(11) | 8
      }
      if (id === 0x3c && body.readUInt32LE(0) === 7) body.writeUInt16LE(body.readUInt16LE(16) | 1, 16)
    }
    file.setBytes(place, data)
    return opened(file.save(), 'Folded.xlsb')
  } finally {
    book.dispose()
  }
}
it('F01 writes row and column groups with their depth into XLSB and restores them after conversion [cap:SH-78]', () => {
  const book = grouped()
  try {
    const source = modernLines(book)
    expect(source.levels).toEqual([2, 3])
    expect(raw(book)).toEqual({
      rows: [
        [1, 15, 0],
        [2, 15, 1],
        [3, 15, 2],
        [4, 24, 33],
        [5, 15, 0],
      ],
      columns: [
        [2, 3, 0x300],
        [8, 8, 0x100],
      ],
      levels: [2, 3],
      summary: 0xc0,
    })
    const copy = opened(given(book.exportXlsb()).bytes, 'Groups.xlsb')
    try {
      expect(modernLines(copy)).toEqual(source)
      given(copy.edit([{ edit: 'setGroup', rows: 'Sheet1!3:3', level: 0 }]))
      expect(raw(copy).levels).toEqual([1, 3])
      given(copy.undo())
      expect(modernLines(copy)).toEqual(source)
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F02 opens a folded XLSB group so that its rows show again and the workbook can leave as XLSB [cap:SH-78]', () => {
  const book = folded()
  try {
    const source = modernLines(book)
    expect(source.rows.filter((row) => row.hidden).map((row) => [row.at, row.level])).toEqual([
      [2, 1],
      [3, 2],
      [4, 1],
    ])
    expect(source.rows.filter((row) => row.folded).map((row) => row.at)).toEqual([5])
    expect(book.exportXlsb()).toHaveProperty('refused', 'unsupported')
    given(
      book.edit([
        { edit: 'setGroup', rows: 'Sheet1!2:4', closed: false },
        { edit: 'setHidden', columns: 'Sheet1!H:H', hidden: false },
      ]),
    )
    expect(modernLines(book).rows.some((row) => row.hidden || row.folded)).toBe(false)
    expect(raw(book).rows).toEqual([
      [1, 15, 0],
      [2, 15, 1],
      [3, 15, 2],
      [4, 24, 33],
      [5, 15, 0],
    ])
  } finally {
    book.dispose()
  }
})
it('F02 keeps an XLSB summary line above its details and left of its columns [cap:SH-78]', () => {
  const start = grouped()
  const file = OfficePackage.open(given(start.exportOffice()).bytes),
    path = 'xl/worksheets/sheet1.xml',
    text = file.text(path) ?? ''
  start.dispose()
  const outline = '<sheetPr><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr>'
  file.setBytes(path, bytesOfText(text.replace(/(<worksheet[^>]*>)(?:<sheetPr\/>)?/, '$1' + outline)))
  const book = opened(file.save(), 'Above.xlsx')
  try {
    expect(modernLines(book).before).toEqual([true, true])
    expect(raw(book).summary).toBe(0)
    const copy = opened(given(book.exportXlsb()).bytes, 'Above.xlsb')
    try {
      expect(modernLines(copy).before).toEqual([true, true])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F01 keeps measured row heights apart from heights chosen by hand across XLSX, XLSB and undo [cap:SH-78]', () => {
  const book = opened(measuredBook('<row r="2" ht="30"'), 'Measured.xlsx')
  try {
    expect(raw(book).rows).toEqual([
      [1, 15, 0],
      [2, 30, 0],
      [3, 15, 0],
    ])
    const copy = opened(given(book.exportXlsb()).bytes, 'Measured.xlsb')
    try {
      const row = { at: 2, height: 30, chosen: false, level: 0, hidden: false, folded: false }
      expect(modernLines(copy).rows).toEqual([row])
      given(copy.edit([{ edit: 'setSize', rows: 'Sheet1!2:2', size: 40 }]))
      expect(modernLines(copy).rows).toEqual([{ ...row, height: 40, chosen: true }])
      expect(raw(copy).rows[1]).toEqual([2, 40, 32])
      given(copy.undo())
      expect(modernLines(copy).rows).toEqual([row])
      given(copy.edit([{ edit: 'setGroup', rows: 'Sheet1!2:2', level: 1 }]))
      expect(modernLines(copy).rows).toEqual([{ ...row, level: 1 }])
      expect(raw(copy).rows[1]).toEqual([2, 30, 1])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
