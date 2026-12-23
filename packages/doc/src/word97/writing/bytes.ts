export type Codes = readonly number[]
export const two = (value: number): Codes => [value & 255, (value >> 8) & 255]
export const four = (value: number): Codes => [...two(value), ...two(value >> 16)]
export function code(number: number, ...operand: Codes): Codes {
  return number >> 13 === 6 ? [...two(number), operand.length, ...operand] : [...two(number), ...operand]
}
export const codeWord = (number: number, value: number): Codes => code(number, ...two(value))

export class Bytes {
  #held = new Uint8Array(4096)
  #view = new DataView(this.#held.buffer)
  #length = 0
  get length(): number {
    return this.#length
  }
  #room(more: number): number {
    const at = this.#length
    this.#length += more
    if (this.#length > this.#held.length) {
      const next = new Uint8Array(Math.max(this.#length, this.#held.length * 2))
      next.set(this.#held)
      this.#held = next
      this.#view = new DataView(next.buffer)
    }
    return at
  }
  readonly byte = (value: number): this => {
    const at = this.#room(1)
    this.#view.setUint8(at, value & 255)
    return this
  }
  readonly word = (value: number): this => {
    const at = this.#room(2)
    this.#view.setUint16(at, value & 0xffff, true)
    return this
  }
  readonly long = (value: number): this => {
    const at = this.#room(4)
    this.#view.setUint32(at, value >>> 0, true)
    return this
  }
  add(more: Uint8Array | Codes): this {
    const at = this.#room(more.length)
    this.#held.set(more, at)
    return this
  }
  text(text: string): this {
    for (let i = 0; i < text.length; i++) this.word(text.charCodeAt(i))
    return this
  }
  fillTo(length: number): this {
    this.#room(Math.max(0, length - this.#length))
    return this
  }
  toNext(multiple: number): this {
    return this.fillTo(Math.ceil(this.#length / multiple) * multiple)
  }
  setWord(at: number, value: number): void {
    this.#view.setUint16(at, value & 0xffff, true)
  }
  setLong(at: number, value: number): void {
    this.#view.setUint32(at, value >>> 0, true)
  }
  done(): Uint8Array {
    return this.#held.slice(0, this.#length)
  }
}
export function wordTable(words: readonly string[], extra = 0): Bytes {
  const out = new Bytes().word(0xffff).word(words.length).word(extra)
  for (const word of words) out.word(word.length).text(word)
  return out
}
export function plex(at: readonly number[], data: readonly (Uint8Array | Codes)[] = []): Bytes {
  const out = new Bytes()
  for (const cp of at) out.long(cp)
  for (const one of data) out.add(one)
  return out
}
