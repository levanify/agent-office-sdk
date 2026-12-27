import { mostCellsRead, mostCharactersRead } from './most-read.data.ts'
import { badXls } from './xls-container.ts'

export const formulaRecords: ReadonlySet<number> = new Set([6, 0x206, 0x406])
export class Biff {
  readonly #view: DataView
  readonly bytes: Uint8Array
  constructor(bytes: Uint8Array) {
    this.bytes = bytes
    this.#view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  }
  byte(at: number): number {
    return this.bytes[at] ?? badXls('Truncated workbook record.')
  }
  word(at: number): number {
    if (at + 2 > this.bytes.length) badXls('Truncated workbook word.')
    return this.#view.getUint16(at, true)
  }
  long(at: number): number {
    if (at + 4 > this.bytes.length) badXls('Truncated workbook index.')
    return this.#view.getUint32(at, true)
  }
  number(at: number): number {
    const result = this.answer(at)
    return typeof result === 'number' ? result : badXls('Invalid workbook number.')
  }
  answer(at: number): number | { readonly error: '#NUM!' } {
    if (at + 8 > this.bytes.length) badXls('Truncated workbook number.')
    const result = this.#view.getFloat64(at, true)
    return Number.isFinite(result) ? result : { error: '#NUM!' }
  }
  text(at: number, count: number, wide: boolean): string {
    const end = at + count * (wide ? 2 : 1)
    if (end > this.bytes.length || count > 32767) badXls('Invalid text length.')
    let text = ''
    for (let i = at; i < end; i += wide ? 2 : 1) text += String.fromCharCode(wide ? this.word(i) : this.byte(i))
    return text
  }
}
function record(data: Biff, at: number, limit: number) {
  const type = data.word(at),
    length = data.word(at + 2),
    end = at + 4 + length
  if (end > limit || length > 8224) badXls('A workbook record exceeds its bounds.')
  const body = new Biff(data.bytes.subarray(at + 4, end))
  return { type, body, end }
}
export function* records(data: Biff, start: number, kind: number, limit = data.bytes.length) {
  const opening = record(data, start, limit)
  if (opening.type !== 0x809 || opening.body.word(0) !== 0x600 || opening.body.word(2) !== kind)
    badXls('Expected an Excel 97–2003 (BIFF8) worksheet or workbook.')
  let at = opening.end,
    nested = 0
  while (at < limit) {
    const { type, body, end } = record(data, at, limit)
    at = end
    if (nested > 0 || type === 0x809) {
      if (type === 0x809 && ++nested > 8) badXls('Too many nested charts.')
      if (type === 0xa) nested--
      continue
    }
    if (type === 0xa) return
    if (type === 0x2f) badXls('Encrypted workbooks cannot be converted.')
    const chunks: Biff[] = [body]
    if (type === 0xfc || type === 0x207 || type === 0x1b6) {
      while (at + 4 <= limit && data.word(at) === 0x3c) {
        const more = record(data, at, limit)
        if (more.body.bytes.length === 0 || chunks.length > 8192) badXls('Invalid continuation record.')
        chunks.push(more.body)
        at = more.end
      }
    }
    yield { type, body, chunks, end: at }
  }
  badXls('Missing end of workbook records.')
}
export function lettersIn(chunks: readonly Biff[], length: number): string {
  let text = ''
  for (const chunk of chunks) {
    if (text.length >= length || chunk.bytes.length === 0) break
    const wide = (chunk.byte(0) & 1) !== 0,
      count = Math.min(length - text.length, Math.floor((chunk.bytes.length - 1) / (wide ? 2 : 1)))
    text += chunk.text(1, count, wide)
  }
  return text
}
export interface FontRun {
  readonly from: number
  readonly font: number
}
export interface Texts {
  readonly values: readonly string[]
  readonly runs: ReadonlyMap<number, readonly FontRun[]>
}
export const strings = (chunks: readonly Biff[], shared: boolean): readonly string[] => texts(chunks, shared).values
export function texts(chunks: readonly Biff[], shared: boolean): Texts {
  let index = 0,
    part = chunks[index] ?? badXls('Missing text.'),
    at = shared ? 8 : 0
  function next() {
    part = chunks[++index] ?? badXls('Missing text continuation.')
    at = 0
  }
  function byte() {
    if (at === part.bytes.length) next()
    return part.byte(at++)
  }
  function word() {
    return byte() + 256 * byte()
  }
  function skip(size: number) {
    while (at + size > part.bytes.length) {
      size -= part.bytes.length - at
      next()
    }
    at += size
  }
  const count = shared ? part.long(4) : 1
  if (count > mostCellsRead) badXls('Too many shared strings.')
  const values: string[] = [],
    runs = new Map<number, readonly FontRun[]>()
  let left = mostCharactersRead
  for (let i = 0; i < count; i++) {
    if (shared && at === part.bytes.length && index === chunks.length - 1) break
    const length = word(),
      flags = byte(),
      rich = (flags & 8) === 0 ? 0 : word(),
      extension = (flags & 4) === 0 ? 0 : word() + 65536 * word()
    left -= length
    if (length > 32767 || left < 0) badXls('Too much cell text.')
    let wide = (flags & 1) !== 0,
      remaining = length,
      value = ''
    while (remaining > 0) {
      if (at === part.bytes.length) {
        next()
        wide = (byte() & 1) !== 0
      }
      const width = wide ? 2 : 1
      const amount = Math.min(remaining, Math.floor((part.bytes.length - at) / width))
      if (amount === 0) badXls('Broken text continuation.')
      value += part.text(at, amount, wide)
      remaining -= amount
      at += amount * width
    }
    if (!value.isWellFormed()) badXls('Invalid Unicode in cell text.')
    if (rich > 0 && rich <= length)
      runs.set(
        values.length,
        Array.from({ length: rich }, () => ({ from: word(), font: word() })),
      )
    else skip(4 * rich)
    values.push(value)
    skip(extension)
  }
  return { values, runs }
}

export function compact(value: number) {
  const buffer = new Uint8Array(8)
  new DataView(buffer.buffer).setUint32(4, value & ~3, true)
  const n = (value & 2) !== 0 ? value >> 2 : new Biff(buffer).number(0)
  return (value & 1) === 0 ? n : n / 100
}
