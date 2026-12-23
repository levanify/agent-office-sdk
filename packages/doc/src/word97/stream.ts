import { NotAnOfficeFile } from '@office/ooxml'
import { windowsLetters } from './codes.data.ts'

export const damaged = (): never => {
  throw new NotAnOfficeFile('This Word 97–2003 file is damaged. A part of it lies outside the file')
}
export class Stream {
  readonly bytes: Uint8Array
  readonly #view: DataView
  constructor(bytes: Uint8Array) {
    this.bytes = bytes
    this.#view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  }
  get length(): number {
    return this.bytes.length
  }
  holds(at: number, length: number): boolean {
    return at >= 0 && length >= 0 && at + length <= this.bytes.length
  }
  #at(at: number, length: number): number {
    return Number.isInteger(at) && this.holds(at, length) ? at : damaged()
  }
  byte(at: number): number {
    return this.#view.getUint8(this.#at(at, 1))
  }
  word(at: number): number {
    return this.#view.getUint16(this.#at(at, 2), true)
  }
  short(at: number): number {
    return this.#view.getInt16(this.#at(at, 2), true)
  }
  long(at: number): number {
    return this.#view.getUint32(this.#at(at, 4), true)
  }
  integer(at: number): number {
    return this.#view.getInt32(this.#at(at, 4), true)
  }
  part(at: number, length: number): Stream {
    return new Stream(this.bytes.subarray(this.#at(at, length), at + length))
  }
  text(at: number, letters: number): string {
    this.#at(at, letters * 2)
    let out = ''
    for (let i = 0; i < letters; i++) out += String.fromCharCode(this.word(at + 2 * i))
    return out
  }
}
export const nothing = (): Stream => new Stream(new Uint8Array())

export interface Plex {
  readonly at: readonly number[]
  readonly count: number
  readonly data: (index: number) => Stream
}
export function plexIn(part: Stream, size: number): Plex {
  const count = part.length < 4 ? 0 : Math.floor((part.length - 4) / (4 + size)),
    at = Array.from({ length: count === 0 ? 0 : count + 1 }, (_, i) => part.long(4 * i))
  return { at, count, data: (index) => part.part(4 * (count + 1) + index * size, size) }
}
export function wordsIn(part: Stream): readonly string[] {
  if (part.length < 6) return []
  const wide = part.word(0) === 0xffff,
    head = wide ? 2 : 0,
    count = part.word(head),
    extra = part.word(head + 2),
    out: string[] = []
  let at = head + 4
  for (let i = 0; i < count && at < part.length; i++) {
    const letters = wide ? part.word(at) : part.byte(at)
    at += wide ? 2 : 1
    out.push(wide ? part.text(at, letters) : oneByteText(part.part(at, letters).bytes))
    at += letters * (wide ? 2 : 1) + extra
  }
  return out
}
export const oneByteText = (bytes: Uint8Array): string =>
  Array.from(bytes, (byte) =>
    String.fromCharCode(byte < 0x80 || byte > 0x9f ? byte : (windowsLetters[byte - 0x80] ?? byte)),
  ).join('')
