import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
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
function send(
  book: Omit<Book, 'exportXlsb'> & {
    readonly exportXlsb?: (copy: 'full' | 'numbers' | 'refresh', place?: string) => ReturnType<Book['exportOffice']>
  },
  copy: 'full' | 'numbers' | 'refresh' = 'full',
  place?: string,
) {
  expect(book).toHaveProperty('exportXlsb')
  const output = book.exportXlsb?.(copy, place)
  if (output === undefined) throw Error('Missing XLSB output')
  return output
}
function sample() {
  const book = workbooks.create('Orders', host())
  value(
    book.edit([
      { edit: 'addSheet', name: 'Total cost' },
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [[2, 4, '=SUM($A$1:B1)', '=IF(C1>5,"yes","no")', true, '=1/0', '=A1<B1', '東京']],
      },
      { edit: 'setCells', at: "'Total cost'!A1", values: [['=Sheet1!$C1*3', '=IFERROR(1/0,8)', '=A1/2']] },
    ]),
  )
  return book
}
const read = (book: Book, at: string) => value(value(book.range(at)).read()).cells[0]?.map((c) => c.error ?? c.value)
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
function tabs(parts: OfficePackage) {
  const root = parts.relations('').find((r) => r.type.endsWith('/officeDocument'))
  if (root === undefined) throw Error('Missing workbook')
  expect(parts.contentType(root.target)).toBe('application/vnd.ms-excel.sheet.binary.macroEnabled.main')
  const relations = parts.relations(root.target)
  const entries = records(parts, root.target)
  expect(entries[0]?.id).toBe(0x83)
  expect(entries.at(-1)?.id).toBe(0x84)
  return entries
    .filter((r) => r.id === 156)
    .map(({ body }) => {
      const start = 12 + 2 * body.readUInt32LE(8)
      const id = body.toString('utf16le', 12, start)
      const name = body.toString('utf16le', start + 4)
      const path = relations.find((rel) => rel.id === id && rel.type.endsWith('/worksheet'))?.target
      if (path === undefined) throw Error('Missing worksheet')
      expect(parts.contentType(path)).toBe('application/vnd.ms-excel.worksheet')
      const sheet = records(parts, path)
      expect(sheet[0]?.id).toBe(0x81)
      expect(sheet.at(-1)?.id).toBe(0x82)
      return { name, formulas: sheet.filter((r) => r.id >= 8 && r.id <= 11) }
    })
}
it('F01 emits independently readable BIFF12 numeric, text, error and boolean caches and live cross-sheet references [cap:SH-78]', () => {
  const book = sample()
  try {
    const revision = book.revision
    const output = value(send(book))
    expect(output).toMatchObject({
      ending: 'xlsb',
      type: 'application/vnd.ms-excel.sheet.binary.macroEnabled.12',
      notCurrent: [],
    })
    expect(value(send(book)).bytes).toEqual(output.bytes)
    expect(book.revision).toBe(revision)
    expect(output.notes?.join(' ')).toMatch(/cached/)
    const pkg = OfficePackage.open(output.bytes)
    const pages = tabs(pkg)
    expect(pages.map((p) => p.name)).toEqual(['Sheet1', 'Total cost'])
    expect(pages[0]?.formulas.map((r) => r.id)).toEqual([9, 8, 11, 10])
    expect(pages[0]?.formulas[0]?.body.readDoubleLE(8)).toBe(6)
    expect(pages[0]?.formulas[1]?.body.toString('utf16le', 12, 18)).toBe('yes')
    expect(pages[0]?.formulas[2]?.body.readUInt8(8)).toBe(7)
    expect(pages[0]?.formulas[3]?.body.readUInt8(8)).toBe(1)
    expect(pages[1]?.formulas.map((r) => r.body.readDoubleLE(8))).toEqual([18, 9])
    const copy = value(workbooks.importOffice(output.bytes, 'Numbers.xlsb', host()))
    try {
      value(value(copy.range('Sheet1!B1')).set([[1]]))
      expect(read(copy, 'Sheet1!A1:H1')).toEqual([2, 1, 3, 'no', true, '#DIV/0!', false, '東京'])
      expect(read(copy, "'Total cost'!A1:C1")).toEqual([9, 8, 4.5])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
  expect(send(book)).toHaveProperty('refused', 'deleted')
})
it('F02 writes BIFF12 date properties, custom formats, wide references and long Unicode strings [cap:SH-78]', () => {
  const book = value(workbooks.importOffice(binaryFixture(), 'Draft.xlsb', host()))
  try {
    const text = 'Z'.repeat(32765) + '🚂'
    value(value(book.range('Plan!K1')).set([[text]]))
    const output = value(send(book))
    const pkg = OfficePackage.open(output.bytes)
    const root = pkg.relations('').find((r) => r.type.endsWith('/officeDocument'))?.target ?? ''
    const style = pkg.relations(root).find((r) => r.type.endsWith('/styles'))?.target ?? ''
    expect(
      records(pkg, root)
        .find((r) => r.id === 0x99)
        ?.body.readUInt32LE(0),
    ).toBe(1)
    expect(
      records(pkg, style)
        .filter((r) => r.id === 44)
        .map((r) => r.body.toString('utf16le', 6)),
    ).toContain('yyyy-mm-dd')
    const copy = value(workbooks.importOffice(output.bytes, 'Dates.xlsb', host()))
    try {
      value(copy.recalculate())
      expect(read(copy, 'Plan!K1')).toEqual([text])
      expect(read(copy, 'Plan!I1:J1')).toEqual(['CA', false])
      value(value(copy.range('Plan!KO70001')).set([[14]]))
      expect(read(copy, 'Plan!KP70001')).toEqual([14])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F11 limits a single-sheet XLSB copy and emits a numbers copy without tokens [cap:SH-78]', () => {
  const book = sample()
  try {
    const output = value(send(book, 'full', 'Total cost'))
    const pages = tabs(OfficePackage.open(output.bytes))
    expect(pages.map((p) => p.name)).toEqual(['Total cost'])
    expect(pages[0]?.formulas.map((f) => f.body.readDoubleLE(8))).toEqual([9])
    expect(output.notes?.join(' ')).toMatch(/cached/)
    const numbers = value(send(book, 'numbers'))
    expect(tabs(OfficePackage.open(numbers.bytes)).flatMap((t) => t.formulas)).toEqual([])
    const copy = value(workbooks.importOffice(numbers.bytes, 'Values.xlsb', host()))
    try {
      value(value(copy.range('Sheet1!B1')).set([[1]]))
      expect(read(copy, "'Total cost'!A1:C1")).toEqual([18, 8, 9])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F04 refuses invalid, protected, hidden and stale XLSB copies without changing the source [cap:SH-78]', () => {
  const book = sample()
  try {
    expect(send(book, 'refresh')).toHaveProperty('refused', 'invalid')
    expect(send(book, 'full', 'Missing')).toHaveProperty('refused', 'invalid')
    value(book.edit([{ edit: 'setHidden', rows: 'Sheet1!1:1', hidden: true }]))
    expect(send(book, 'numbers', 'Total cost')).toHaveProperty('refused', 'unsupported')
    value(book.undo())
    value(book.edit([{ edit: 'protectSheet', sheet: 'Sheet1', on: true }]))
    expect(send(book)).toHaveProperty('refused', 'unsupported')
    value(book.undo())
    value(
      book.edit([
        { edit: 'setCalculation', inExcel: 'manual' },
        {
          edit: 'setCells',
          at: 'Sheet1!A4',
          values: [
            ['Region', 'Quarter', 'Sales'],
            ['East', 'Q1', 5],
            ['West', 'Q2', 7],
          ],
        },
        { edit: 'setTable', name: 'Orders', range: 'Sheet1!A4:C6' },
        {
          edit: 'setPivot',
          at: 'Sheet1!F4',
          source: 'Orders',
          rows: 'Region',
          columns: 'Quarter',
          values: 'Sales',
          aggregate: 'sum',
        },
      ]),
    )
    expect(value(book.pivots())[0]?.state).toBe('current')
    value(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!C5', values: [[11]] },
        { edit: 'setCells', at: 'Sheet1!B1', values: [[9]] },
      ]),
    )
    expect(value(book.pivots())[0]?.state).toBe('stale')
    const revision = book.revision
    expect(send(book)).toHaveProperty('refused', 'unconfirmed')
    expect(book.revision).toBe(revision)
  } finally {
    book.dispose()
  }
})
