import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { OfficePackage, child, childrenOf, numberAt, attribute } from '@office/ooxml'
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
function styleAt(bytes: Uint8Array, address: string) {
  const pkg = OfficePackage.open(bytes)
  const styles = pkg.xml('xl/styles.xml')
  const rows = child(pkg.xml('xl/worksheets/sheet1.xml'), 'sheetData')
  const cell = childrenOf(rows, 'row')
    .flatMap((row) => childrenOf(row, 'c'))
    .find((c) => attribute(c, 'r') === address)
  const xf = childrenOf(child(styles, 'cellXfs'), 'xf')[numberAt(cell, 's') ?? 0]
  const element = (table: string, item: string) =>
    childrenOf(child(styles, table), item)[numberAt(xf, item + 'Id') ?? 0]
  const font = element('fonts', 'font')
  const fill = child(element('fills', 'fill'), 'patternFill')
  return { font, fill, border: element('borders', 'border'), alignment: child(xf, 'alignment') }
}
function words(...fields: readonly number[]) {
  const data = Buffer.alloc(fields.length * 2)
  for (const [i, n] of fields.entries()) data.writeUInt16LE(n, i * 2)
  return data
}
function styled(mode: 'ordinary' | 'broken' | 'missing') {
  const pkg = OfficePackage.open(binaryFixture())
  const root = 'grid/style.bin'
  const text = Buffer.from('Aptos', 'utf16le')
  const style = Buffer.concat([
    Buffer.from([0x96, 2, 0]),
    Buffer.from([0xe3, 4, 4]),
    words(1, 0),
    Buffer.from([0x2b, 35]),
    words(275, 7, 700, 1),
    Buffer.from([2, 2, 0, 0, 5, 0, 0, 0, 0x12, 0x34, 0x56, 255, 0]),
    words(5, 0),
    text,
    Buffer.from([0xe4, 4, 0]),
    Buffer.from([0xdb, 4, 4]),
    words(1, 0),
    Buffer.from([0x2d, 68]),
    words(1, 0),
    Buffer.from([5, 0, 0, 0, 0x64, 0x91, 0xab, 255]),
    Buffer.alloc(56),
    Buffer.from([0xdc, 4, 0]),
    Buffer.from([0xe9, 4, 4]),
    words(2, 0),
    Buffer.from([0x2f, 16]),
    words(0, 0, mode === 'missing' ? 2 : 0, 0, 0, 0x032d, 0x104a, 0x3f),
    Buffer.from([0x2f, mode === 'broken' ? 8 : 16]),
    words(0, 14, 0, 0),
    ...(mode === 'broken' ? [] : [words(0, 0, 0x1010, 1)]),
    Buffer.from([0xea, 4, 0, 0x97, 2, 0]),
  ])
  pkg.setBytes(root, style)
  return workbooks.importOffice(pkg.save(), 'Styled.xlsb', host())
}
it('F01 keeps a directly encoded binary font, colored fill and rotated alignment in XLSX [cap:SH-78]', () => {
  const book = value(styled('ordinary'))
  try {
    const { font, fill, alignment } = styleAt(value(book.exportOffice()).bytes, 'A1')
    expect(attribute(child(font, 'name'), 'val')).toBe('Aptos')
    expect(numberAt(child(font, 'sz'), 'val')).toBe(13.75)
    expect(child(font, 'b')).toBeDefined()
    expect(child(font, 'i')).toBeDefined()
    expect(attribute(child(font, 'u'), 'val')).toBe('double')
    expect(attribute(child(font, 'vertAlign'), 'val')).toBe('superscript')
    expect(attribute(child(font, 'color'), 'rgb')).toBe('FF123456')
    expect(attribute(fill, 'patternType')).toBe('solid')
    expect(attribute(child(fill, 'fgColor'), 'rgb')).toBe('FF6491AB')
    expect(alignment?.attributes).toMatchObject({
      horizontal: 'center',
      vertical: 'center',
      textRotation: '45',
      wrapText: '1',
      indent: '3',
    })
  } finally {
    book.dispose()
  }
})
it('F03 rejects invalid XLSB formatting links and short cell styles [cap:SH-78]', () => {
  for (const mode of ['broken', 'missing'] as const) {
    const result = styled(mode)
    if (!isRefusal(result)) result.dispose()
    expect(result).toHaveProperty('refused', 'invalid')
  }
})
it('F02 distinguishes BIFF12 styles sharing a number code and retains color, lines, stacked text and undo [cap:SH-78]', () => {
  const book = workbooks.create('Budget', host())
  try {
    value(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[2, 4]] },
        { edit: 'setStyle', range: 'Sheet1!A1:B1', numberFormat: '0.00' },
        {
          edit: 'setStyle',
          range: 'Sheet1!A1',
          font: { bold: true, italic: true, size: 15, strike: true, colour: '#769ABC' },
          fill: '#FFCC99',
          borders: { bottom: { kind: 'double', colour: '#AA1122' }, left: 'thin' },
          alignment: { across: 'centre', wrap: true },
        },
        {
          edit: 'setStyle',
          range: 'Sheet1!B1',
          font: { colour: { theme: 'accent1', lighter: 0.25 } },
          alignment: { turn: 255 },
        },
      ]),
    )
    const output = value(book.exportXlsb())
    const bytes = Buffer.from(OfficePackage.open(output.bytes).bytes('xl/styles.bin') ?? [])
    expect(bytes.includes(Buffer.from([5, 0, 0, 0, 0x76, 0x9a, 0xbc, 255]))).toBe(true)
    expect(bytes.includes(Buffer.from([5, 0, 0, 0, 255, 0xcc, 0x99, 255]))).toBe(true)
    expect(bytes.includes(Buffer.from([6, 0, 5, 0, 0, 0, 0xaa, 0x11, 0x22, 255]))).toBe(true)
    const copy = value(workbooks.importOffice(output.bytes, 'Budget.xlsb', host()))
    try {
      value(copy.edit([{ edit: 'setStyle', range: 'Sheet1!A1', fill: '#114466' }]))
      value(copy.undo())
      const modern = value(copy.exportOffice())
      const first = styleAt(modern.bytes, 'A1'),
        second = styleAt(modern.bytes, 'B1')
      expect(child(first.font, 'strike')).toBeDefined()
      expect(attribute(child(first.fill, 'fgColor'), 'rgb')).toBe('FFFFCC99')
      expect(attribute(child(first.border, 'bottom'), 'style')).toBe('double')
      expect(attribute(child(child(first.border, 'bottom'), 'color'), 'rgb')).toBe('FFAA1122')
      expect(attribute(child(first.border, 'left'), 'style')).toBe('thin')
      expect(attribute(first.alignment, 'horizontal')).toBe('center')
      expect(attribute(second.alignment, 'textRotation')).toBe('255')
      expect(numberAt(child(second.font, 'color'), 'theme')).toBe(4)
      expect(numberAt(child(second.font, 'color'), 'tint')).toBeCloseTo(0.25, 4)
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F11 warns when a gradient is reduced to one fill color in XLSB [cap:SH-78]', () => {
  const book = workbooks.create('Gradients', host())
  try {
    value(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[12]] },
        { edit: 'setStyle', range: 'Sheet1!A1', fill: { pattern: 'gradient', colour: '#112244', back: '#FFEEFF' } },
      ]),
    )
    const output = value(book.exportXlsb())
    expect(output.notes?.join(' ')).toMatch(/gradient.*solid/i)
    const copy = value(workbooks.importOffice(output.bytes, 'Colors.xlsb', host()))
    try {
      const { fill } = styleAt(value(copy.exportOffice()).bytes, 'A1')
      expect(attribute(fill, 'patternType')).toBe('solid')
      expect(attribute(child(fill, 'fgColor'), 'rgb')).toBe('FF112244')
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
