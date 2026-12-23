import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { OfficePackage } from '@office/ooxml'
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
const read = (book: Book, at: string) => value(value(book.range(at)).read()).cells[0]?.map((c) => c.error ?? c.value)
function data(...numbers: readonly number[]) {
  const b = Buffer.alloc(numbers.length * 4)
  for (const [i, n] of numbers.entries()) b.writeUInt32LE(n, i * 4)
  return b
}
function field(name: string, flags: number, tokens: Buffer) {
  const str = Buffer.from(name, 'utf16le')
  const body = Buffer.concat([
    data(flags),
    Buffer.from([0]),
    data(0xffffffff, name.length),
    str,
    data(tokens.length),
    tokens,
    data(0, 0xffffffff),
  ])
  return Buffer.concat([Buffer.from([39, body.length]), body])
}
function named(mode: 'ordinary' | 'hidden' | 'duplicate' | 'truncated') {
  const pkg = OfficePackage.open(binaryFixture())
  const book = Buffer.from(pkg.bytes('grid/book.bin') ?? []),
    page = Buffer.from(pkg.bytes('grid/data.bin') ?? [])
  const sheet = Buffer.from([0xe1, 2, 0, 0xe5, 2, 0, 0xea, 2, 16, ...data(1, 0, 0, 0), 0xe2, 2, 0])
  const code = Buffer.from([0x3b, 0, 0, ...data(0, 0), 0, 0, 1, 0])
  const amounts = field('Amounts', mode === 'hidden' ? 1 : 0, code)
  if (mode === 'truncated') amounts.writeUInt32LE(42, 29)
  const additional = field(mode === 'duplicate' ? 'amounts' : 'NotPublic', 1, Buffer.from([0x1e, 8, 0]))
  pkg.setBytes('grid/book.bin', Buffer.concat([book.subarray(0, -3), sheet, additional, amounts, book.subarray(-3)]))
  const location = page.indexOf(Buffer.from([9, 43, 2, 0, 0, 0]))
  if (location < 0) throw Error('Missing numeric formula')
  const tokens = Buffer.from([0x23, 2, 0, 0, 0, 0x19, 16, 0, 0])
  const changed = Buffer.concat([
    page.subarray(0, location),
    Buffer.from([9, 26 + tokens.length]),
    page.subarray(location + 2, location + 20),
    data(tokens.length),
    tokens,
    data(0),
    page.subarray(location + 45),
  ])
  pkg.setBytes('grid/data.bin', changed)
  return workbooks.importOffice(pkg.save(), 'Names.xlsb', host())
}
function names(bytes: Uint8Array) {
  const p = OfficePackage.open(bytes)
  const data = Buffer.from(p.bytes('xl/workbook.bin') ?? [])
  const result: string[] = []
  let at = 0
  function size() {
    let total = 0
    for (let shift = 0; shift < 28; shift += 7) {
      const b = data.readUInt8(at++)
      total += (b & 127) << shift
      if (b < 128) return total
    }
    throw Error('Invalid length')
  }
  while (at < data.length) {
    const id = size(),
      length = size()
    if (id === 39) {
      expect(data.readUInt32LE(at)).toBe(0)
      expect(data.readUInt32LE(at + 5)).toBe(0xffffffff)
      result.push(data.toString('utf16le', at + 13, at + 13 + 2 * data.readUInt32LE(at + 9)))
    }
    at += length
  }
  return result
}
it('F02 binds BIFF12 names by index after an omitted hidden definition, with undo and XLSX reopening [cap:SH-78]', () => {
  const book = value(named('ordinary'))
  try {
    expect(book.notes.join(' ')).toMatch(/names/i)
    value(value(book.range('Plan!A1')).set([[10]]))
    expect(read(book, 'Plan!C1')).toEqual([12.25])
    value(book.undo())
    expect(read(book, 'Plan!C1')).toEqual([5.75])
    const copy = value(workbooks.importOffice(value(book.exportOffice()).bytes, 'Names.xlsx', host()))
    try {
      value(value(copy.range('Plan!B1')).set([[5]]))
      expect(read(copy, 'Plan!C1')).toEqual([8.5])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F03 refuses truncated XLSB name operands and never rebinds hidden or colliding entries [cap:SH-78]', () => {
  for (const mode of ['hidden', 'duplicate'] as const) {
    const book = value(named(mode))
    try {
      value(value(book.range('Plan!A1')).set([[100]]))
      expect(read(book, 'Plan!C1')).toEqual([5.75])
      expect(names(value(book.exportXlsb()).bytes)).toEqual([])
    } finally {
      book.dispose()
    }
  }
  const broken = named('truncated')
  if (!isRefusal(broken)) broken.dispose()
  expect(broken).toHaveProperty('refused', 'invalid')
})
function sample() {
  const book = workbooks.create('Rates', host())
  value(
    book.edit([
      { edit: 'addSheet', name: 'Rate card' },
      { edit: 'setCells', at: "'Rate card'!KO70001", values: [[3, 4, 5]] },
      { edit: 'setName', name: 'Amounts', means: "='Rate card'!$KO$70001:$KP$70001" },
      { edit: 'setName', name: 'UnitPrice', means: "='Rate card'!$KQ$70001" },
      { edit: 'setName', name: 'Factor', means: '=2' },
      { edit: 'setName', name: 'Enabled', means: '=TRUE' },
      { edit: 'setName', name: 'Caption', means: '="Rate"' },
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [['=SUM(amounts)*UnitPrice', '=A1*Factor', '=IF(Enabled,Caption,"Off")']],
      },
    ]),
  )
  return book
}
it('F01 writes visible BIFF12 range, cell and scalar names and recalculates through the modern grid [cap:SH-78]', () => {
  const book = sample()
  try {
    const output = value(book.exportXlsb())
    expect(names(output.bytes).toSorted()).toEqual(['Amounts', 'Caption', 'Enabled', 'Factor', 'UnitPrice'])
    const copy = value(workbooks.importOffice(output.bytes, 'Names.xlsb', host()))
    try {
      value(copy.recalculate())
      expect(read(copy, 'Sheet1!A1:C1')).toEqual([35, 70, 'Rate'])
      value(value(copy.range("'Rate card'!KO70001")).set([[5]]))
      expect(read(copy, 'Sheet1!A1:C1')).toEqual([45, 90, 'Rate'])
      value(
        copy.edit([
          { edit: 'setName', name: 'Factor', means: '=3' },
          { edit: 'setName', name: 'Enabled', means: '=FALSE' },
        ]),
      )
      expect(read(copy, 'Sheet1!A1:C1')).toEqual([45, 135, 'Off'])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F11 exports only included references from a selected XLSB sheet and excludes all names from values copies [cap:SH-78]', () => {
  const book = sample()
  try {
    expect(names(value(book.exportXlsb('full', 'Rate card')).bytes).toSorted()).toEqual(['Amounts', 'UnitPrice'])
    expect(names(value(book.exportXlsb('numbers')).bytes)).toEqual([])
    const one = value(book.exportXlsb('full', 'Sheet1'))
    expect(names(one.bytes)).toEqual([])
    expect(one.notes?.join(' ')).toMatch(/cached/)
  } finally {
    book.dispose()
  }
})
