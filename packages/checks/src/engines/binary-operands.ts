import { OfficePackage } from '@office/ooxml'
import { streamsIn } from './old-workbook.ts'

export type CopyKind = 'xls' | 'xlsb'
export interface Operand {
  readonly what: 'cell' | 'range' | 'name' | 'call' | 'array'
  readonly as: 'reference' | 'value' | 'array'
  readonly id: number | undefined
}
interface Written {
  readonly type: number
  readonly body: Buffer
}
const classes = ['reference', 'value', 'array'] as const,
  classed: ReadonlyMap<number, Operand['what']> = new Map([
    [0, 'array'],
    [1, 'call'],
    [2, 'call'],
    [3, 'name'],
    [4, 'cell'],
    [5, 'range'],
    [26, 'cell'],
    [27, 'range'],
  ])
function* oldRecords(data: Buffer): Generator<Written> {
  for (let at = 0; at + 4 <= data.length;) {
    const end = at + 4 + data.readUInt16LE(at + 2)
    yield { type: data.readUInt16LE(at), body: data.subarray(at + 4, end) }
    at = end
  }
}
function* newRecords(data: Buffer): Generator<Written> {
  let at = 0
  const variable = (): number => {
    let n = 0
    for (let shift = 0; ; shift += 7) {
      const byte = data.readUInt8(at++)
      n |= (byte & 127) << shift
      if (byte < 128) return n
    }
  }
  while (at < data.length) {
    const type = variable(),
      length = variable()
    yield { type, body: data.subarray(at, at + length) }
    at += length
  }
}
function tokenSize(tokens: Buffer, at: number, kind: CopyKind): number {
  const raw = tokens.readUInt8(at),
    wide = kind === 'xlsb' ? 2 : 0
  if (raw >= 3 && raw <= 22) return 1
  if (raw === 23)
    return kind === 'xlsb'
      ? 3 + 2 * tokens.readUInt16LE(at + 1)
      : 3 + tokens.readUInt8(at + 1) * (1 + (tokens.readUInt8(at + 2) & 1))
  if (raw === 25) return (tokens.readUInt8(at + 1) & 4) === 0 ? 4 : 6 + 2 * tokens.readUInt16LE(at + 2)
  if (raw === 28 || raw === 29) return 2
  if (raw === 30) return 3
  if (raw === 31) return 9
  const sizes: Readonly<Record<number, number>> = {
      0: kind === 'xlsb' ? 15 : 8,
      1: 3,
      2: 4,
      3: 5,
      4: 5 + wide,
      5: 9 + 2 * wide,
      26: 7 + wide,
      27: 11 + 2 * wide,
    },
    size = sizes[raw & 31]
  if (raw < 32 || size === undefined) throw Error('Unknown token ' + raw.toString(16))
  return size
}
function operandsIn(tokens: Buffer, kind: CopyKind): readonly Operand[] {
  const found: Operand[] = []
  for (let at = 0; at < tokens.length; at += tokenSize(tokens, at, kind)) {
    const raw = tokens.readUInt8(at),
      what = raw < 32 ? undefined : classed.get(raw & 31),
      as = classes[(raw >> 5) - 1]
    if (what === undefined || as === undefined) continue
    const id = what === 'call' ? tokens.readUInt16LE(at + (raw & 31)) : undefined
    found.push({ what, as, id })
  }
  return found
}
export function formulasInCopy(bytes: Uint8Array, kind: CopyKind): ReadonlyMap<string, readonly Operand[]> {
  const found = new Map<string, readonly Operand[]>()
  const keep = (row: number, column: number, tokens: Buffer) =>
    found.set(row + 1 + '/' + (column + 1), operandsIn(tokens, kind))
  if (kind === 'xls') {
    for (const { type, body } of oldRecords(Buffer.from(streamsIn(bytes)?.get('Workbook') ?? [])))
      if (type === 6) keep(body.readUInt16LE(0), body.readUInt16LE(2), body.subarray(22, 22 + body.readUInt16LE(20)))
    return found
  }
  let row = 0
  const sheet = Buffer.from(OfficePackage.open(bytes).bytes('xl/worksheets/sheet1.bin') ?? [])
  for (const { type, body } of newRecords(sheet)) {
    if (type === 0) row = body.readUInt32LE(0)
    if (type < 8 || type > 11) continue
    const size = type === 8 ? 4 + 2 * body.readUInt32LE(8) : type === 9 ? 8 : 1,
      at = 10 + size
    keep(row, body.readUInt32LE(0), body.subarray(at + 4, at + 4 + body.readUInt32LE(at)))
  }
  return found
}
