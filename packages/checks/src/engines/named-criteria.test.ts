import { expect, it } from 'vitest'
import { bytesOfText, checkPackage, OfficePackage } from '@office/ooxml'
import { emptyWorkbook, writeWorkbook, readWorkbook } from '@office/sheet'
import { comparedCells } from './public-workbooks.ts'
import { oldWorkbook } from './old-workbook.ts'
import { withSourceCriteria } from './named-criteria.ts'

function record(kind: number, body: Buffer) {
  const head = Buffer.alloc(4)
  head.writeUInt16LE(kind)
  head.writeUInt16LE(body.length, 2)
  return Buffer.concat([head, body])
}

function name(text: string, definition = Buffer.alloc(0)) {
  const head = Buffer.alloc(15)
  head[3] = text.length
  head.writeUInt16LE(definition.length, 4)
  return record(0x18, Buffer.concat([head, Buffer.from(text), definition]))
}

function condition(column: number, index: number, ...expression: readonly number[]) {
  const head = Buffer.alloc(22)
  head.writeUInt16LE(4)
  head.writeUInt16LE(column, 2)
  head.writeUInt16LE(0xffff, 12)
  head[6] = 2
  head[8] = 0x1d
  const body = Buffer.from([0x43, index, 0, 0, 0, ...expression])
  head.writeUInt16LE(body.length, 20)
  return record(6, Buffer.concat([head, body]))
}

function original() {
  const bytes = Buffer.alloc(512 * 11)
  bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0)
  bytes.writeUInt16LE(3, 26)
  bytes.writeUInt16LE(0xfffe, 28)
  bytes.writeUInt16LE(9, 30)
  bytes.writeUInt16LE(6, 32)
  bytes.writeUInt32LE(1, 44)
  bytes.writeUInt32LE(1, 48)
  bytes.writeUInt32LE(4096, 56)
  bytes.writeUInt32LE(0xfffffffe, 60)
  bytes.writeUInt32LE(0xfffffffe, 68)
  bytes.fill(0xff, 80, 1024)
  bytes.writeUInt32LE(0xfffffffd, 512)
  bytes.writeUInt32LE(0xfffffffe, 516)
  for (let i = 2; i < 10; i++) bytes.writeUInt32LE(i === 9 ? 0xfffffffe : i + 1, 512 + 4 * i)
  const directory = bytes.subarray(1024, 1536)
  directory.write('Root Entry', 0, 'utf16le')
  directory[64] = 22
  directory[66] = 5
  directory[76] = 1
  directory.write('Workbook', 128, 'utf16le')
  directory[192] = 18
  directory[194] = 2
  directory.writeUInt32LE(2, 244)
  directory.writeUInt32LE(4096, 248)
  const begin = (kind: number) => record(0x809, Buffer.from([0, 6, kind, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]))
  const end = record(0xa, Buffer.alloc(0))
  const sheet = record(0x85, Buffer.from([0, 0, 0, 0, 0, 0, 4, 0, ...Buffer.from('Grid')]))
  const globals = [
    begin(5),
    sheet,
    name('Width'),
    name('Active'),
    name('Units'),
    name('Bound', Buffer.from([0x1e, 1, 0])),
    name('Cost'),
    name('COST'),
    end,
  ]
  sheet.writeUInt32LE(Buffer.concat(globals).length, 4)
  const records = [
    begin(0x10),
    condition(5, 2, 0x1d, 0, 0xb),
    condition(6, 1, 0x1e, 15, 0, 9),
    condition(7, 3, 0x1e, 8, 0, 6, 0x1e, 3, 0, 0xb),
    condition(8, 1, 0x1e, 15, 0, 9),
    condition(9, 4, 0x1e, 15, 0, 9),
    condition(10, 5, 0x1e, 15, 0, 9),
    condition(11, 1, 0x1e, 15, 0, 0x3),
    end,
  ]
  bytes.set(Buffer.concat([...globals, ...records]), 1536)
  return bytes
}

function converted(sheet = 'Grid', extra = '') {
  const labels = ['Entry', 'Width', 'Active', 'Units']
  const header = labels.map((text, i) => `<c r="${'ABCD'[i]}1" t="str"><v>${text}</v></c>`).join('')
  const first =
    '<row r="2"><c r="A2"><v>40</v></c><c r="B2"><v>22</v></c><c r="C2" t="b"><v>0</v></c><c r="D2"><v>24</v></c></row>'
  const second =
    '<row r="3"><c r="A3"><v>50</v></c><c r="B3"><v>12</v></c><c r="C3" t="b"><v>1</v></c><c r="D3"><v>32</v></c></row>'
  const criteria = ['=FALSE()', '&lt;15', '/8=3', '&lt;16', '&lt;15', '&lt;15', '+15', '&lt;15']
    .map((tail, i) => `<c r="${'FGHIJKLM'[i]}5" t="e"><f>#NAME?${tail}</f><v>#NAME?</v></c>`)
    .join('')
  const formulas = ['F', 'G', 'H']
    .map((col) => `<c r="${col}6"><f>DGET(A1:D3,1,${col}4:${col}5)</f><v>999</v></c>`)
    .join('')
  const rows = `<row r="1">${header}</row>${first}${second}<row r="5">${criteria}</row><row r="6">${formulas}</row>`
  const pack = OfficePackage.open(
    writeWorkbook(emptyWorkbook('Test'), { copy: 'full', now: '2026-12-20T00:00:00Z' }).bytes,
  )
  const main = 'xl/workbook.xml',
    part = pack.relations(main).find((r) => r.type.endsWith('/worksheet'))?.target
  if (part === undefined) throw Error('Missing worksheet')
  pack.setBytes(
    main,
    bytesOfText(
      (pack.text(main) ?? '')
        .replace('name="Sheet1"', 'name="' + sheet + '"')
        .replace('</sheets>', '</sheets>' + extra),
    ),
  )
  pack.setBytes(
    part,
    bytesOfText(
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
        rows +
        '</sheetData></worksheet>',
    ),
  )
  return pack.save()
}

it('N05 replays lost BIFF names from their original operands and keeps both DGET outcomes [cap:FN-DGET]', () => {
  const source = original(),
    before = converted()
  expect(oldWorkbook(source)?.sheets[0]?.results.get('5/6')).toBe('#NAME?')
  const result = withSourceCriteria(source, before)
  expect(result.changes).toEqual([
    { sheet: 'Grid', cell: 'F5', converted: '#NAME?=FALSE()', original: 'Active=FALSE' },
    { sheet: 'Grid', cell: 'G5', converted: '#NAME?<15', original: 'Width<15' },
    { sheet: 'Grid', cell: 'H5', converted: '#NAME?/8=3', original: 'Units/8=3' },
  ])
  expect(checkPackage(OfficePackage.open(result.bytes))).toEqual([])
  const values = (input: Uint8Array) => {
    const book = readWorkbook(input, { title: 'Grid', zone: 'UTC' }).book
    const keys = ['6/6', '6/7', '6/8', '5/6', '5/7', '5/8']
    const output = comparedCells(book, new Map(keys.map((key) => [book.sheets[0]?.id + '/' + key, 0])))
    return keys.map((key) => output.find((c) => c.place === 'Grid ' + key)?.ours)
  }
  expect(values(before)).toEqual(['#VALUE!', '#VALUE!', '#VALUE!', '#NAME?', '#NAME?', '#NAME?'])
  expect(values(result.bytes)).toEqual(['40', '50', '40', '#NAME?', '#NAME?', '#NAME?'])
  expect(source).toEqual(original())
  expect(before).toEqual(converted())
  const formulas = (bytes: Uint8Array) => {
    const book = readWorkbook(bytes, { title: 'Grid', zone: 'UTC' }).book
    return comparedCells(book, new Map([9, 10, 11, 12, 13].map((col) => [book.sheets[0]?.id + '/5/' + col, 0]))).map(
      (c) => c.formula,
    )
  }
  expect(formulas(before)).toHaveLength(5)
  expect(formulas(result.bytes)).toEqual(formulas(before))
})

it('N05 refuses missing sheet identity and preserves existing bindings during DGET replay [cap:FN-DGET]', () => {
  const source = original()
  expect(() => withSourceCriteria(source, converted('Changed'))).toThrow(RangeError)
  const local = converted('Grid', '<definedNames><definedName name="width">123</definedName></definedNames>')
  expect(withSourceCriteria(source, local).changes.map((c) => c.cell)).toEqual(['F5', 'H5'])
})
