const end = 0xfffffffe
function directory(bytes: Buffer, at: number, name: string, kind: number, first: number, length: number) {
  bytes.write(name, at, 'utf16le')
  bytes.writeUInt16LE((name.length + 1) * 2, at + 64)
  bytes[at + 66] = kind
  bytes[at + 67] = 1
  bytes.fill(255, at + 68, at + 80)
  if (kind === 5) bytes.writeUInt32LE(1, at + 76)
  bytes.writeUInt32LE(first, at + 116)
  bytes.writeUInt32LE(length, at + 120)
}
function envelope(data: Buffer, mini: boolean) {
  const sectors = mini ? Math.ceil(data.length / 512) : 8
  const bytes = Buffer.alloc((3 + sectors + Number(mini)) * 512)
  bytes.write('d0cf11e0a1b11ae1', 0, 'hex')
  bytes.writeUInt16LE(62, 24)
  bytes.writeUInt16LE(3, 26)
  bytes.writeUInt16LE(65534, 28)
  bytes.writeUInt16LE(9, 30)
  bytes.writeUInt16LE(6, 32)
  bytes.writeUInt32LE(1, 44)
  bytes.writeUInt32LE(1, 48)
  bytes.writeUInt32LE(4096, 56)
  bytes.writeUInt32LE(mini ? sectors + 2 : end, 60)
  bytes.writeUInt32LE(Number(mini), 64)
  bytes.writeUInt32LE(end, 68)
  bytes.fill(255, 80, 1024)
  bytes.writeUInt32LE(0xfffffffd, 512)
  bytes.writeUInt32LE(end, 516)
  for (let i = 0; i < sectors; i++) bytes.writeUInt32LE(i === sectors - 1 ? end : i + 3, 520 + i * 4)
  if (mini) {
    bytes.writeUInt32LE(end, 520 + sectors * 4)
    const offset = 1536 + sectors * 512
    bytes.fill(255, offset)
    for (let i = 0; i * 64 < data.length; i++)
      bytes.writeUInt32LE((i + 1) * 64 >= data.length ? end : i + 1, offset + i * 4)
  }
  directory(bytes, 1024, 'Root Entry', 5, mini ? 2 : end, mini ? sectors * 512 : 0)
  directory(bytes, 1152, 'Workbook', 2, mini ? 0 : 2, mini ? data.length : 4096)
  data.copy(bytes, 1536)
  return bytes
}
function words(...values: number[]) {
  const bytes = Buffer.alloc(values.length * 2)
  for (const [index, value] of values.entries()) bytes.writeUInt16LE(value, index * 2)
  return bytes
}
function record(kind: number, ...pieces: Buffer[]) {
  const body = Buffer.concat(pieces)
  return Buffer.concat([words(kind, body.length), body])
}
function numeric(value: number) {
  const bytes = Buffer.alloc(8)
  bytes.writeDoubleLE(value)
  return bytes
}
function expression(column: number, value: Buffer, tokens: readonly number[]) {
  return record(6, words(0, column, 0), value, words(0, 0, 0, tokens.length), Buffer.from(tokens))
}
export const wornName = 'Plan of all that is left to do in 2003'
export function legacyFixture(
  mode:
    | 'plain'
    | 'mini'
    | 'unsupported'
    | 'encrypted'
    | 'earlier'
    | 'protected'
    | 'worn'
    | 'oversized'
    | 'cycle'
    | 'truncated' = 'plain',
) {
  const opening = (type: number) =>
    record(0x809, words(mode === 'earlier' ? 0x500 : 0x600, type, 0xdbb, 1997, 0x41, 0, 6, 0))
  const endRecord = record(10)
  const globals = Buffer.concat([
    opening(5),
    record(0x22, words(0)),
    record(0xe0, Buffer.alloc(20)),
    ...(mode === 'protected' ? [record(0x12, words(1)), record(0x13, words(0xca7f))] : []),
    record(0xfc, words(1, 0, 1, 0, 4), Buffer.from([0, 61, 65])),
    record(0x3c, Buffer.from([1]), Buffer.from('東京', 'utf16le')),
    ...(mode === 'worn' ? [record(0x41e, words(7, 900), Buffer.from([0, 48]))] : []),
    ...(mode === 'encrypted' ? [record(0x2f, words(0, 0, 0))] : []),
  ])
  const named = mode === 'worn' ? wornName : 'Plan',
    title = record(0x85, words(0, 0, 0), Buffer.from([named.length, 0]), Buffer.from(named))
  title.writeUInt32LE(globals.length + title.length + endRecord.length, 4)
  const entries = Buffer.concat([
    globals,
    title,
    endRecord,
    opening(16),
    record(0x12, words(Number(mode === 'protected'))),
    ...(mode === 'protected'
      ? [
          record(0x63, words(1)),
          record(0x13, words(0xca7f)),
          record(0x867, words(0x867, 0, 0, 0, 0, 0, 2), Buffer.from([1]), words(0xffff, 0xffff, 0x4004, 0)),
        ]
      : []),
    record(0x203, words(0, mode === 'oversized' ? 256 : 0, 0), numeric(mode === 'worn' ? Number.NaN : 3.5)),
    ...(mode === 'worn' ? [record(0x225, words(2, 255)), record(0x7d, words(20, 256, 2000, 0, 1, 0))] : []),
    record(0xbd, words(0, 1, 0, 18, 0, 0, 503, 0, 2)),
    expression(
      3,
      numeric(8.75),
      mode === 'unsupported' ? [0x39, 0, 0, 1, 0, 0, 0] : [0x25, 0, 0, 0, 0, 0, 0, 2, 192, 0x19, 0x10, 0, 0],
    ),
    record(0xfd, words(0, 4, 0, 0, 0)),
    record(0x205, words(0, 5, 0, 1)),
    record(0x205, words(0, 6, 0, 0x107)),
    expression(
      7,
      words(0, 0, 0, 65535),
      [
        0x44, 0, 0, 3, 192, 0x1e, 8, 0, 0xd, 0x19, 2, 8, 0, 0x17, 1, 0, 89, 0x19, 8, 11, 0, 0x17, 1, 0, 78, 0x19, 8, 3,
        0, 0x42, 3, 1, 0,
      ],
    ),
    record(0x207, words(1), Buffer.from([0, 89])),
    endRecord,
  ])
  const data = envelope(entries, mode === 'mini')
  if (mode === 'worn') data.writeUInt32LE(1, 512 + 4 * (1 + data.readUInt32LE(1152 + 120) / 512))
  if (mode === 'cycle') data.writeUInt32LE(2, 520)
  if (mode === 'truncated') return data.subarray(0, data.length - 512)
  return data
}
