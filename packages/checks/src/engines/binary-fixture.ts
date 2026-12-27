import { OfficePackage } from '@office/ooxml'
const bytes = (...values: readonly number[]) => Buffer.from(values)
const variable = (n: number) => (n < 128 ? bytes(n) : bytes((n & 127) | 128, n >> 7))
function record(id: number, ...parts: readonly Buffer[]) {
  const body = Buffer.concat(parts)
  return Buffer.concat([variable(id), variable(body.length), body])
}
function integers(...fields: readonly number[]) {
  const data = Buffer.alloc(fields.length * 4)
  for (const [i, n] of fields.entries()) data.writeUInt32LE(n, i * 4)
  return data
}
const text = (s: string) => Buffer.concat([integers(s.length), Buffer.from(s, 'utf16le')])
function number(n: number) {
  const data = Buffer.alloc(8)
  data.writeDoubleLE(n)
  return data
}
const row = (i: number) => record(0, integers(i, 0), bytes(44, 1, 0, 0, 0), integers(1, 0, 9))
function formula(kind: number, col: number, value: Buffer, tokens: Buffer, extra: Buffer = Buffer.alloc(0)) {
  return record(
    kind,
    integers(col, 0),
    value,
    bytes(0, 0),
    integers(tokens.length),
    tokens,
    integers(extra.length),
    extra,
  )
}
type Mode =
  | 'ordinary'
  | 'duplicate'
  | 'missing'
  | 'truncated'
  | 'protected'
  | 'unreadable lock'
  | 'outside'
  | 'wrong'
  | 'unsupported'
  | 'group'
export function binaryFixture(mode: Mode = 'ordinary') {
  const zip = new OfficePackage(new Map())
  const base = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
  const root = 'grid/book.bin',
    type = 'application/vnd.ms-excel.'
  zip.relate('', base + 'officeDocument', root)
  const rel = zip.relate(root, base + (mode === 'wrong' ? 'chartsheet' : 'worksheet'), 'grid/data.bin')
  zip.relate(root, base + 'styles', 'grid/style.bin')
  zip.relate(root, base + 'sharedStrings', 'grid/strings.bin')
  zip.setBytes(
    root,
    Buffer.concat([
      record(0x83),
      record(0x99, integers(1, 0, 0)),
      record(0x8f),
      record(0x9c, integers(0, 1), text(rel), text('Plan')),
      record(0x90),
      record(0x84),
    ]),
    type + 'sheet.binary.macroEnabled.main',
  )
  zip.setBytes(
    'grid/style.bin',
    Buffer.concat([
      record(0x116),
      record(0x267, integers(1)),
      record(0x2c, bytes(164, 0), text('yyyy-mm-dd')),
      record(0x268),
      record(0x269, integers(2)),
      record(0x2f, Buffer.alloc(16)),
      record(0x2f, bytes(0, 0, 164, 0), Buffer.alloc(10), bytes(1, 0)),
      record(0x26a),
      record(0x117),
    ]),
    type + 'styles',
  )
  zip.setBytes(
    'grid/strings.bin',
    Buffer.concat([
      record(0x9f, integers(1, 1)),
      record(0x13, bytes(0), text('=東京' + 'A'.repeat(100))),
      record(0xa0),
    ]),
    type + 'sharedStrings',
  )
  const pointer = bytes(1, 1, 0, 0, 0),
    group = bytes(0x4c, 0, 0, 0, 0, 255, 255, 0x1e, 2, 0, 5)
  const data = Buffer.concat([
    record(0x81),
    record(0x91),
    row(0),
    record(2, integers(0, 0, 1403)),
    record(5, integers(mode === 'duplicate' ? 0 : 1, 0), number(2.25)),
    formula(
      9,
      2,
      number(5.75),
      mode === 'unsupported'
        ? bytes(0x39, 0, 0, 1, 0, 0, 0)
        : bytes(0x25, 0, 0, 0, 0, 0, 0, 0, 0, 0, 192, 1, 192, 0x19, 16, 0, 0),
    ),
    record(7, integers(3, 0, mode === 'missing' ? 4 : 0)),
    record(6, integers(4, 0), text('おはよう')),
    record(3, integers(5, 0), bytes(7)),
    record(4, integers(6, 0), bytes(1)),
    record(5, integers(7, 1), number(1)),
    formula(8, 8, text('CA'), bytes(0x17, 1, 0, 67, 0, 0x17, 1, 0, 65, 0, 8)),
    formula(10, 9, bytes(0), bytes(0x44, 0, 0, 0, 0, 0, 192, 0x44, 0, 0, 0, 0, 1, 192, 9)),
    row(1),
    record(5, integers(0, 0), number(8)),
    formula(9, 1, number(16), pointer, integers(1)),
    record(0x1ab, integers(1, mode === 'group' ? 1 : 2, 1, 1, group.length), group, integers(0)),
    row(2),
    record(5, integers(0, 0), number(9)),
    formula(9, 1, number(18), pointer, integers(1)),
    row(mode === 'outside' ? 1048576 : 70000),
    record(5, integers(300, 0), number(6)),
    formula(9, 301, number(6), bytes(0x44, 112, 17, 1, 0, 44, 193)),
    record(0x92),
    ...(mode === 'protected'
      ? [record(0x217, bytes(0x7f, 0xca), integers(1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 0, 0, 1, 1, 0))]
      : []),
    ...(mode === 'unreadable lock' ? [record(0x217, bytes(0x7f, 0xca), integers(1, 1))] : []),
    record(0x82),
  ])
  zip.setBytes('grid/data.bin', mode === 'truncated' ? data.subarray(0, -1) : data, type + 'worksheet')
  return zip.save()
}
