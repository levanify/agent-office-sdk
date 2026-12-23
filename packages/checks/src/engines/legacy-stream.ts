import { flatCompound } from './compound-bytes.ts'

export function words(...values: readonly number[]): Buffer {
  const bytes = Buffer.alloc(values.length * 2)
  for (const [i, value] of values.entries()) bytes.writeUInt16LE(value, i * 2)
  return bytes
}
export function double(value: number): Buffer {
  const bytes = Buffer.alloc(8)
  bytes.writeDoubleLE(value)
  return bytes
}
export function record(kind: number, ...pieces: readonly Uint8Array[]): Buffer {
  const body = Buffer.concat(pieces)
  return Buffer.concat([words(kind, body.length), body])
}
export const opening = (kind: number, version = 0x600): Buffer =>
  record(0x809, words(version, kind, 0xdbb, 1997, 0x41, 0, 6, 0))
export const closing = record(10)
export const number = (row: number, column: number, value: number): Buffer =>
  record(0x203, words(row, column, 0), double(value))
export function formula(kind: number, row: number, column: number, answer: number | string, tokens: readonly number[]) {
  const cache = typeof answer === 'number' ? double(answer) : words(0, 0, 0, 65535),
    own = record(kind, words(row, column, 0), cache, words(0, 0, 0, tokens.length), Buffer.from(tokens))
  return typeof answer === 'number'
    ? own
    : Buffer.concat([own, record(0x207, words(answer.length), Buffer.from([0]), Buffer.from(answer, 'latin1'))])
}
interface Tab {
  readonly name: string
  readonly kind?: 'sheet' | 'chart' | 'macro'
  readonly records: readonly Uint8Array[]
}
const kinds = { sheet: [0, 0x10], macro: [1, 0x40], chart: [2, 0x20] } as const
export function legacyStream(tabs: readonly Tab[], globals: readonly Uint8Array[] = []): Buffer {
  const head = Buffer.concat([opening(5), record(0x22, words(0)), record(0xe0, Buffer.alloc(20)), ...globals]),
    label = ({ name, kind = 'sheet' }: Tab, start: number): Buffer =>
      record(
        0x85,
        words(start & 0xffff, start >>> 16),
        Buffer.from([0, kinds[kind][0], name.length, 0]),
        Buffer.from(name),
      ),
    pages = tabs.map(({ kind = 'sheet', records }) => Buffer.concat([opening(kinds[kind][1]), ...records, closing]))
  let start = head.length + closing.length + tabs.reduce((size, tab) => size + label(tab, 0).length, 0)
  const labels = tabs.map((tab, i) => {
    const made = label(tab, start)
    start += pages[i]?.length ?? 0
    return made
  })
  return Buffer.concat([head, ...labels, closing, ...pages])
}
export const legacyFile = (stream: Uint8Array): Uint8Array => flatCompound(new Map([['Workbook', stream]]))
