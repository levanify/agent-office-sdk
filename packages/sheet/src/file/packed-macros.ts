import { NotReadable } from './compound-file.ts'

const chunkSize = 4096,
  largestCode = 32 * 1024 * 1024
class Unpacked {
  #bytes = new Uint8Array(chunkSize)
  #length = 0
  get length(): number {
    return this.#length
  }
  readonly add = (byte: number): void => {
    if (this.#length >= largestCode) throw new NotReadable('The code of this macro is too large')
    if (this.#length === this.#bytes.length) {
      const more = new Uint8Array(this.#bytes.length * 2)
      more.set(this.#bytes)
      this.#bytes = more
    }
    this.#bytes[this.#length++] = byte
  }
  readonly at = (place: number): number => {
    const byte = place < 0 || place >= this.#length ? undefined : this.#bytes[place]
    if (byte === undefined) throw new NotReadable('The code of this macro is damaged')
    return byte
  }
  get done(): Uint8Array {
    return this.#bytes.subarray(0, this.#length)
  }
}
function unpackChunk(bytes: Uint8Array, from: number, to: number, out: Unpacked): void {
  const start = out.length
  let at = from
  while (at < to) {
    const flags = bytes[at++] ?? 0
    for (let bit = 0; bit < 8 && at < to; bit++) {
      if (((flags >> bit) & 1) === 0) {
        out.add(bytes[at++] ?? 0)
        continue
      }
      const token = (bytes[at] ?? 0) | ((bytes[at + 1] ?? 0) << 8),
        far = Math.max(4, 32 - Math.clz32(Math.max(0, out.length - start - 1))),
        length = (token & (0xffff >> far)) + 3,
        offset = (token >> (16 - far)) + 1
      at += 2
      if (offset > out.length - start) throw new NotReadable('The code of this macro is damaged')
      for (let i = 0; i < length; i++) out.add(out.at(out.length - offset))
    }
  }
}
export function unpacked(bytes: Uint8Array): Uint8Array {
  if (bytes[0] !== 1) throw new NotReadable('The code of this macro is packed in an unknown way')
  const out = new Unpacked()
  for (let at = 1; at + 2 <= bytes.length;) {
    const head = (bytes[at] ?? 0) | ((bytes[at + 1] ?? 0) << 8),
      to = Math.min(bytes.length, at + (head & 0x0fff) + 3)
    if (((head >> 12) & 7) !== 3) throw new NotReadable('The code of this macro is damaged')
    if (head >> 15 === 1) unpackChunk(bytes, at + 2, to, out)
    else for (let i = at + 2; i < to; i++) out.add(bytes[i] ?? 0)
    at = to
  }
  return out.done
}
