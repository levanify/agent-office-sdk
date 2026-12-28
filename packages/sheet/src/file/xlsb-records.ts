import { NotAnOfficeFile } from '@office/ooxml'
import { Biff } from './xls-records.ts'

export const binaryType = 'application/vnd.ms-excel.'
export function invalidBinary(reason: string): never {
  throw new NotAnOfficeFile('Cannot import this BIFF12 workbook. ' + reason)
}
export function binaryText(body: Biff, at: number) {
  const count = body.long(at)
  const text = body.text(at + 4, count, true)
  if (!text.isWellFormed()) invalidBinary('Invalid Unicode text.')
  return text
}
export function* binaryRecords(bytes: Uint8Array, opening: number, closing: number) {
  let at = 0,
    future = 0,
    count = 0
  function field(limit: number) {
    let n = 0
    for (let i = 0; i < limit; i++) {
      const value = bytes[at++] ?? invalidBinary('Truncated record header.')
      n |= (value & 127) << (7 * i)
      if (value < 128) return n
    }
    return invalidBinary('Invalid length or record identifier.')
  }
  while (at < bytes.length) {
    const type = field(2),
      length = field(4)
    if (++count > 4_000_000 || at + length > bytes.length) invalidBinary('Invalid record bounds.')
    const body = new Biff(bytes.subarray(at, at + length))
    at += length
    if (count === 1) {
      if (type !== opening || length !== (opening === 0x9f ? 8 : 0)) invalidBinary('Missing opening record.')
      if (type === 0x9f) yield { type, body }
    } else if (type === 0x23) future++
    else if (type === 0x24) {
      if (future === 0) invalidBinary('Missing extension start.')
      future--
    } else if (future > 0) continue
    else if (type === closing) {
      if (at !== bytes.length || length !== 0) invalidBinary('Invalid last record.')
      return
    } else yield { type, body }
  }
  invalidBinary('Missing end of stream.')
}
interface Group {
  readonly lastRow: number
  readonly lastColumn: number
  readonly bytes: Uint8Array
}
export function parsedBytes(body: Biff, at: number) {
  const n = body.long(at)
  const start = at + 4,
    end = start + n
  if (n === 0 || end + 4 + body.long(end) !== body.bytes.length) invalidBinary('Invalid formula length.')
  return { tokens: body.bytes.subarray(start, end), extra: new Biff(body.bytes.subarray(end + 4)) }
}
export function binaryGroups(data: Uint8Array) {
  const groups = new Map<number, Group>()
  for (const { type, body } of binaryRecords(data, 0x81, 0x82)) {
    if (type !== 0x1ab) continue
    const row = body.long(0),
      lastRow = body.long(4),
      column = body.long(8),
      lastColumn = body.long(12),
      key = row * 16384 + column
    const { tokens } = parsedBytes(body, 16)
    if (
      row > lastRow ||
      lastRow > 1048575 ||
      column > lastColumn ||
      lastColumn > 16383 ||
      groups.size >= 65536 ||
      groups.has(key)
    )
      invalidBinary('Invalid shared formula.')
    groups.set(key, { lastRow, lastColumn, bytes: tokens })
  }
  return (body: Biff, at: number, row: number, column: number) => {
    const { tokens, extra } = parsedBytes(body, at)
    if (tokens[0] !== 1 || tokens.length !== 5) return { tokens, shared: false }
    const firstRow = new Biff(tokens).long(1),
      firstColumn = extra.long(0)
    if (firstColumn >= 16384 || firstRow >= 1048576) invalidBinary('Invalid anchor.')
    const group = groups.get(firstRow * 16384 + firstColumn)
    if (group === undefined) return { tokens, shared: false }
    if (row < firstRow || row > group.lastRow || column < firstColumn || column > group.lastColumn)
      invalidBinary('Cell outside its shared formula.')
    return { tokens: group.bytes, shared: true }
  }
}
