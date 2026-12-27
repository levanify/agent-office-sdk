import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { double, formula, legacyFile, legacyStream, number, record, words } from './legacy-stream.ts'

function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw Error(item.message)
  return item
}
function opened(bytes: Uint8Array) {
  let count = 0
  return value(
    workbooks.importOffice(bytes, 'Rent.xls', {
      context: () => ({
        now: '2026-12-20T11:00:00.000Z',
        author: 'owner',
        ids: { next: () => 'row' + ++count },
        linked: () => undefined,
        upload: () => undefined,
      }),
    }),
  )
}
const long = (...values: readonly number[]): Buffer => Buffer.concat(values.map((v) => words(v & 0xffff, v >>> 16)))
const wide = (text: string): Buffer =>
  Buffer.concat([words(text.length), Buffer.from([0]), Buffer.from(text, 'latin1')])
const font = (colour: number, weight = 400): Buffer =>
  record(0x31, words(200, 0, colour, weight, 0), Buffer.from([0, 2, 0, 0, 5, 0]), Buffer.from('Arial'))
const style = (fontIndex: number, format: number, lines: number, shade: number): Buffer =>
  record(0xe0, words(fontIndex, format, 0, 0x20, 0, lines, 0, 8, shade === 0 ? 0 : 0x400, shade))
const olive = '556B2F',
  looks = [
    font(0x7fff),
    font(9, 700),
    record(0x92, words(2), Buffer.from([0, 0, 0, 0, 0x55, 0x6b, 0x2f, 0])),
    record(0x41e, words(164), wide('0.0"x"')),
    style(1, 164, 0x1111, 9),
    style(0, 9, 0, 0),
  ]
function saved(records: readonly Uint8Array[], globals: readonly Uint8Array[] = looks) {
  const book = opened(legacyFile(legacyStream([{ name: 'Rent', records }], globals)))
  const file = OfficePackage.open(value(book.exportOffice()).bytes),
    text = (path: string) => file.text(path) ?? ''
  return { book, sheet: text('xl/worksheets/sheet1.xml'), styles: text('xl/styles.xml'), file }
}
it('F01 keeps fonts, colours of the palette, borders, fills and number formats of an XLS file [cap:SH-74]', () => {
  const { book, sheet, styles } = saved([
    record(0x208, words(1, 0, 256, 300, 0, 0, 0x80, 2)),
    record(0x7d, words(3, 3, 2560, 2, 0, 0)),
    record(0x203, words(0, 0, 1), double(4)),
    record(0x201, words(0, 1, 1)),
    record(0xbe, words(0, 4, 1, 2, 5)),
  ])
  expect(styles).toContain(olive)
  expect(styles).toMatch(/formatCode="0\.0(&quot;|\\)x/)
  expect(styles).toMatch(/<b( val="1")?\/>/)
  expect(styles).toMatch(/<left style="thin"/)
  for (const place of ['A1', 'B1', 'E1', 'F1']) expect(sheet).toMatch(new RegExp(`<c r="${place}" s="[1-9]`))
  expect(sheet).toMatch(/<row r="2"[^>]* s="[1-9]/)
  expect(sheet).toMatch(/<col [^>]*min="4"[^>]*style="[1-9]/)
  book.dispose()
})
it('F01 keeps merged cells, frozen panes, page settings and breaks of an XLS file [cap:SH-74]', () => {
  const { book, sheet } = saved([
    record(0x81, words(0x100)),
    record(0x1b, words(1, 12, 0, 255)),
    record(0x14, wide('&CRent roll')),
    record(0x26, double(0.25)),
    record(0xa1, words(9, 100, 1, 1, 2, 0, 0, 0), double(0.5), double(0.4), words(1)),
    number(0, 0, 4),
    record(0xe5, words(3, 0, 1, 0, 1, 1, 2, 1, 2, 5, 5, 5, 5)),
    record(0x23e, words(0xbc, 0, 0, 64, 0, 0, 0, 0, 0)),
    record(0xa0, words(3, 4)),
    record(0x41, words(1, 2, 2, 1, 0)),
    record(0x1aa, words(0)),
    record(0xa1, words(9, 100, 1, 1, 7, 0, 2, 0), double(0.5), double(0.4), words(1)),
    record(0x14, wide('&COther view')),
    record(0x1ab, words(1)),
  ])
  expect(sheet).toContain('<mergeCell ref="A1:B2"/>')
  expect(sheet.match(/<mergeCell /g)).toHaveLength(1)
  expect(sheet).toMatch(/<pane [^>]*xSplit="1"[^>]*ySplit="2"/)
  expect(sheet).toMatch(/showGridLines="0"/)
  expect(sheet).toMatch(/zoomScale="75"/)
  expect(sheet).toMatch(/<pageMargins left="0\.25"/)
  expect(sheet).toMatch(/orientation="landscape"/)
  expect(sheet).toMatch(/fitToHeight="2"/)
  expect(sheet).toContain('Rent roll')
  expect(sheet).toMatch(/<brk id="12"/)
  book.dispose()
})
it('F01 keeps comments, links, input rules and conditional formats of an XLS file [cap:SH-74]', () => {
  const note = 'Ask the owner',
    address = Buffer.concat([Buffer.from('https://example.com/a', 'utf16le'), words(0)]),
    less = [0x1e, 5, 0]
  const { book, sheet, file } = saved([
    number(0, 0, 4),
    record(0x5d, words(0x15, 18, 25, 7, 0, 0, 0, 0, 0, 0, 0, 0, 0)),
    record(0x1b6, words(0, 0, 0, 0, 0, note.length, 16, 0, 0)),
    record(0x3c, Buffer.from([0]), Buffer.from(note, 'latin1')),
    record(0x3c, Buffer.alloc(16)),
    record(0x1c, words(0, 0, 0, 7), wide('Ana'), Buffer.from([0])),
    record(
      0x1b8,
      words(1, 1, 0, 0),
      Buffer.from('d0c9ea79f9bace118c8200aa004ba90b', 'hex'),
      long(2, 3),
      Buffer.from('e0c9ea79f9bace118c8200aa004ba90b', 'hex'),
      long(address.length),
      address,
    ),
    record(
      0x1be,
      long(0x500101),
      ...['\0', '\0', '\0', '\0'].map(wide),
      words(less.length, 0),
      Buffer.from(less),
      words(0, 0, 1, 0, 3, 2, 2),
    ),
    record(0x1b0, words(1, 1, 0, 3, 0, 0, 1, 0, 3, 0, 0)),
    record(
      0x1b1,
      Buffer.from([1, 5]),
      words(less.length, 0),
      long(0x20000000),
      words(0),
      words(0x400, 9 | (9 << 7)),
      Buffer.from(less),
    ),
  ])
  expect(file.paths.some((path) => /comments/i.test(path) && (file.text(path) ?? '').includes(note))).toBe(true)
  expect(sheet).toMatch(/<hyperlink ref="A2"/)
  expect(file.text('xl/worksheets/_rels/sheet1.xml.rels')).toContain('https://example.com/a')
  expect(sheet).toMatch(
    /<dataValidation [^>]*operator="lessThan"[^>]*sqref="C1:C4"|sqref="C1:C4"[^>]*operator="lessThan"/,
  )
  expect(sheet).toMatch(/<conditionalFormatting sqref="A1:A4"><cfRule type="cellIs"[^>]*operator="greaterThan"/)
  expect(file.text('xl/styles.xml')).toMatch(new RegExp(`<dxf>.*${olive}.*</dxf>`, 's'))
  book.dispose()
})
it('F01 keeps array formulas and data tables of an XLS file live [cap:SH-74]', () => {
  const range = [0x25, 0, 0, 1, 0, 0, 0, 0, 0],
    twice = [...range, 0x1e, 2, 0, 5]
  const { book } = saved([
    number(0, 0, 4),
    number(1, 0, 6),
    formula(6, 0, 1, 8, [1, 0, 0, 1, 0]),
    record(0x221, words(0, 1), Buffer.from([1, 1]), words(0, 0, 0, twice.length), Buffer.from(twice)),
    formula(6, 1, 1, 12, [1, 0, 0, 1, 0]),
    formula(6, 3, 1, 8, [0x24, 0, 0, 1, 0]),
    number(4, 0, 10),
    formula(6, 4, 1, 20, [2, 4, 0, 1, 0]),
    record(0x236, words(4, 4), Buffer.from([1, 1]), words(0, 0, 0, 0, 0)),
  ])
  const read = () => value(value(book.range('Rent!B1:B5')).read()).cells.map((line) => line[0]?.error ?? line[0]?.value)
  expect(read()).toEqual([8, 12, undefined, 8, 20])
  value(value(book.range('Rent!A1')).set([[5]]))
  expect(read().slice(0, 4)).toEqual([10, 12, undefined, 10])
  expect(book.notes.join(' ')).not.toMatch(/Rent!B/)
  book.dispose()
})
